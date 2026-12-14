"""Multi-sheet Excel importer and exact-style Excel exporter with live formulas."""
from __future__ import annotations

import math
import re
from copy import copy
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Callable, Optional

import openpyxl
from openpyxl.cell.cell import Cell
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from app.calculator import build_timeline_slots, compute_contract
from app.models import (
    Contract,
    DEFAULT_MONTHS,
    LineItem,
    Section,
    SubtotalGroup,
    infer_contract_status,
    normalize_client_name,
)
from app.paths import template_xlsx_path


_YM_RE = re.compile(r"^\s*(\d{4})\s*[-/.年]\s*(\d{1,2})\s*月?\s*$")
_NON_SERVICE_KEYWORDS = (
    "空白基质",
    "采血管",
    "冻存管",
    "冻存盒",
    "标签",
    "运输",
    "代采",
    "储存",
)


def _normalize_ym(val) -> Optional[str]:
    """Convert Excel date serial, datetime, or string ('2025-4', '2026-01') to 'YYYY-MM'."""
    if val is None:
        return None
    if isinstance(val, (datetime, date)):
        return f"{val.year:04d}-{val.month:02d}"
    if isinstance(val, (int, float)) and 30000 < val < 70000:
        d = date(1899, 12, 30) + timedelta(days=int(val))
        return f"{d.year:04d}-{d.month:02d}"
    s = str(val).strip()
    m = _YM_RE.match(s)
    if m:
        return f"{int(m.group(1)):04d}-{int(m.group(2)):02d}"
    return None


def _to_float(val) -> Optional[float]:
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace(",", "")
    if not s or s == "-":
        return None
    try:
        return float(s)
    except ValueError:
        return None


def _cell_str(val) -> str:
    if val is None:
        return ""
    return str(val).strip()


def _sanitize_sheet_name(name: str, existing: set[str]) -> str:
    cleaned = re.sub(r"[\[\]:*?/\\]", "_", name.strip()) or "Sheet"
    cleaned = cleaned[:31]
    base = cleaned
    idx = 2
    while cleaned in existing:
        suffix = f"_{idx}"
        cleaned = base[: 31 - len(suffix)] + suffix
        idx += 1
    existing.add(cleaned)
    return cleaned


def list_excel_sheets(xlsx_path: Path) -> list[str]:
    wb = openpyxl.load_workbook(str(xlsx_path), read_only=True, data_only=True)
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


def preview_excel_sheets(
    xlsx_path: Path,
    progress_cb: Optional[Callable[[int, int, str], None]] = None,
    should_cancel: Optional[Callable[[], bool]] = None,
) -> list[dict]:
    """Quickly inspect every sheet's metadata so users can preview & check which sheets to import."""
    wb = openpyxl.load_workbook(str(xlsx_path), read_only=True, data_only=True)
    results: list[dict] = []
    try:
        names = list(wb.sheetnames)
        total = len(names)
        for s_idx, sname in enumerate(names, start=1):
            if should_cancel and should_cancel():
                break
            if progress_cb:
                progress_cb(s_idx, total, sname)
            ws = wb[sname]
            rows_head: list[tuple] = []
            for idx, row in enumerate(ws.iter_rows(min_row=1, max_row=10, max_col=12, values_only=True)):
                rows_head.append(row)
                if idx >= 9:
                    break
            row1 = rows_head[0] if rows_head else ()
            client_name = normalize_client_name(_cell_str(row1[0])) if len(row1) > 0 else ""
            contract_no = ""
            is_package = False
            pm_name = ""
            project_name = ""
            has_contract_hdr = False

            for col_i in range(min(len(row1), 10)):
                txt = _cell_str(row1[col_i])
                nxt = _cell_str(row1[col_i + 1]) if col_i + 1 < len(row1) else ""
                if txt == "合同号":
                    contract_no = nxt
                    has_contract_hdr = True
                elif "打包合同" in txt:
                    is_package = nxt == "是"
                    has_contract_hdr = True
                elif txt.upper().startswith("PM"):
                    pm_name = nxt
                    has_contract_hdr = True
                elif txt == "项目名称":
                    project_name = nxt
                    has_contract_hdr = True

            has_price_hdr = False
            for r_vals in rows_head[1:8]:
                if len(r_vals) >= 4 and "未税总价" in _cell_str(r_vals[3]):
                    has_price_hdr = True
                    break

            is_contract_like = has_contract_hdr or has_price_hdr
            results.append(
                {
                    "sheet_name": sname,
                    "client_name": client_name,
                    "contract_no": contract_no,
                    "pm_name": pm_name,
                    "project_name": project_name,
                    "is_package": is_package,
                    "is_contract_like": is_contract_like,
                }
            )
    finally:
        wb.close()
    return results


def _detect_timeline(
    ws_val: Worksheet, ws_f: Worksheet, ym_row: int, hdr_row: int
) -> tuple[list[str], dict[str, tuple[int, int]], list[SubtotalGroup]]:
    """Scan J..max_column to detect month (data, rev) column pairs and inserted subtotal columns."""
    months: list[str] = []
    month_col_map: dict[str, tuple[int, int]] = {}
    subtotals: list[SubtotalGroup] = []

    max_col = ws_val.max_column
    c = 10  # Column J
    last_ym = ""
    months_since_last_sub: list[str] = []

    while c <= max_col:
        ym = _normalize_ym(ws_val.cell(ym_row, c).value)
        hdr = _cell_str(ws_val.cell(hdr_row, c).value)
        next_hdr = _cell_str(ws_val.cell(hdr_row, c + 1).value) if c + 1 <= max_col else ""

        if ym and (hdr == "数据" or "确认收入" in next_hdr or "结算" in next_hdr):
            if ym not in month_col_map:
                months.append(ym)
                month_col_map[ym] = (c, c + 1)
                months_since_last_sub.append(ym)
            last_ym = ym
            c += 2
            continue

        if "合计" in hdr or "小计" in hdr:
            # First try reading exact referenced revenue columns from formula in ws_f
            grp_months: list[str] = []
            rev_col_to_ym = {rcol: m for m, (_dcol, rcol) in month_col_map.items()}
            for scan_r in range(hdr_row + 1, min(ws_f.max_row + 1, hdr_row + 25)):
                f_val = ws_f.cell(scan_r, c).value
                if isinstance(f_val, str) and f_val.startswith("="):
                    refs = re.findall(r"\$?([A-Z]{1,3})\$?\d+", f_val)
                    found = []
                    for col_let in refs:
                        cidx = openpyxl.utils.column_index_from_string(col_let)
                        if cidx in rev_col_to_ym and rev_col_to_ym[cidx] not in found:
                            found.append(rev_col_to_ym[cidx])
                    if found:
                        grp_months = found
                        break
            if not grp_months:
                year_match = re.search(r"(20\d{2})", hdr)
                if year_match:
                    yr = year_match.group(1)
                    grp_months = [m for m in months if m.startswith(f"{yr}-")]
                else:
                    grp_months = list(months_since_last_sub)
            subtotals.append(
                SubtotalGroup(
                    id=0,
                    contract_id=0,
                    name=hdr,
                    after_ym=last_ym,
                    months=grp_months,
                    sort_order=len(subtotals),
                )
            )
            months_since_last_sub = []
            c += 1
            continue

        c += 1

    if not months:
        months = list(DEFAULT_MONTHS)
    return months, month_col_map, subtotals


def _infer_fee_type(
    section_type: str, item_name: str, f_formula: Optional[str]
) -> str:
    if f_formula and isinstance(f_formula, str) and f_formula.startswith("="):
        # e.g., =B6*$B$82 -> service; =B12 -> non_service
        if "*" in f_formula:
            return "service"
        return "non_service"
    if section_type == "reagent":
        return "non_service"
    if section_type == "blood_kit":
        if "手册" in item_name:
            return "service"
        return "non_service"
    for kw in _NON_SERVICE_KEYWORDS:
        if kw in item_name:
            return "non_service"
    return "service"


def _is_discount_price_label(text: str) -> bool:
    """Match '优惠价', '优惠后总价', '优惠后总计（非服务费不参与折扣）', etc."""
    t = text.strip()
    return ("优惠" in t) and ("价" in t or "总" in t)


def _parse_single_sheet(
    ws_val: Worksheet, ws_f: Worksheet, sheet_name: str, workbook_id: int, sort_order: int
) -> Contract:
    max_row = ws_val.max_row

    # 1. Row 1 Contract metadata
    client_name = normalize_client_name(_cell_str(ws_val.cell(1, 1).value))
    contract_no = ""
    is_package = False
    pm_name = ""
    project_name = ""
    for col in range(1, 10):
        txt = _cell_str(ws_val.cell(1, col).value)
        nxt = _cell_str(ws_val.cell(1, col + 1).value)
        if txt == "合同号":
            contract_no = nxt
        elif "打包合同" in txt:
            is_package = nxt == "是"
        elif txt.upper().startswith("PM"):
            pm_name = nxt
        elif txt == "项目名称":
            project_name = nxt

    # 2. Find first section header row to detect timeline
    first_ym_row = 2
    first_hdr_row = 3
    for r in range(2, min(max_row + 1, 15)):
        d_val = _cell_str(ws_val.cell(r, 4).value)
        if "未税总价" in d_val:
            first_hdr_row = r
            first_ym_row = r - 1
            break

    months, month_col_map, subtotals = _detect_timeline(
        ws_val, ws_f, first_ym_row, first_hdr_row
    )

    # 3. Walk rows to extract sections, line items, and bottom discount_price
    sections: list[Section] = []
    discount_price: Optional[float] = None
    r = 2
    while r <= max_row:
        a_val = _cell_str(ws_val.cell(r, 1).value)
        b_val = _cell_str(ws_val.cell(r, 2).value)

        # Bottom summary section
        if _is_discount_price_label(a_val):
            for dp_col in (2, 3, 4, 5):
                dp = _to_float(ws_val.cell(r, dp_col).value)
                if dp is not None:
                    discount_price = dp
                    break
            r += 1
            continue
        if a_val in ("服务费总计", "非服务费总计", "最终合同总计", "折扣系数"):
            r += 1
            continue

        # Detect start of a section
        next_d = _cell_str(ws_val.cell(r + 1, 4).value) if r + 1 <= max_row else ""
        is_section_start = (
            a_val == "检测指标"
            or a_val in ("采血包&手册", "试剂&耗材", "其他费用")
            or (a_val != "" and "未税总价" in next_d and a_val != "费用汇总组成")
        )
        if not is_section_start:
            r += 1
            continue

        # Parse section header row (r) and table header row (r+1)
        if a_val == "检测指标":
            sec_type = "assay"
            sec_title = b_val
            matrix = ""
            for col in range(3, 9):
                if "基质" in _cell_str(ws_val.cell(r, col).value):
                    matrix = _cell_str(ws_val.cell(r, col + 1).value)
                    break
        elif "采血包" in a_val:
            sec_type = "blood_kit"
            sec_title = a_val
            matrix = ""
        elif "试剂" in a_val and "耗材" in a_val:
            sec_type = "reagent"
            sec_title = a_val
            matrix = ""
        else:
            sec_type = "other"
            sec_title = a_val
            matrix = ""

        # Read "是否提交系统" flags from row r-1 (rev_col of each month pair)
        month_flags: dict[str, str] = {}
        flag_row = r - 1
        if flag_row >= 1:
            for ym, (_dcol, rcol) in month_col_map.items():
                f_txt = _cell_str(ws_val.cell(flag_row, rcol).value)
                if f_txt and f_txt != "是否提交系统":
                    month_flags[ym] = f_txt

        hdr_row = r + 1
        col_a_hdr = _cell_str(ws_val.cell(hdr_row, 1).value) or "工作内容"
        col_b_hdr = str(ws_val.cell(hdr_row, 2).value or "未税单价（元）")
        col_c_hdr = _cell_str(ws_val.cell(hdr_row, 3).value) or "数量"

        items: list[LineItem] = []
        r = hdr_row + 1
        while r <= max_row:
            item_a = _cell_str(ws_val.cell(r, 1).value)
            if item_a == "费用汇总组成":
                # Skip summary block (费用汇总组成 / 服务费 / 非服务费)
                r += 3
                break
            if item_a in ("服务费总计", "非服务费总计", "最终合同总计", "折扣系数") or _is_discount_price_label(item_a):
                break
            if not item_a:
                r += 1
                continue

            raw_b = ws_val.cell(r, 2).value
            raw_c = ws_val.cell(r, 3).value
            raw_d = ws_val.cell(r, 4).value
            raw_f = ws_val.cell(r, 6).value
            raw_g = ws_val.cell(r, 7).value
            remark = _cell_str(ws_val.cell(r, 5).value)
            topic_no = _cell_str(ws_val.cell(r, 9).value)
            f_formula = ws_f.cell(r, 6).value

            b_num = _to_float(raw_b)
            c_num = _to_float(raw_c)
            d_num = _to_float(raw_d)
            f_num = _to_float(raw_f)
            g_num = _to_float(raw_g)
            d_str = _cell_str(raw_d)

            unit_price = 0.0
            quantity = 0.0
            direct_untaxed = 0.0
            direct_tax_unit = 0.0

            is_dcsj_reagent = sec_type == "reagent" and topic_no.upper().startswith("DCSJ")

            if d_str == "据实结算":
                if g_num is not None and g_num != 0:
                    pricing_mode = "direct_tax_unit"
                    direct_tax_unit = round(g_num, 2)
                else:
                    pricing_mode = "actual"
            elif b_num is None and c_num is None:
                if is_dcsj_reagent and g_num is not None and g_num != 0:
                    pricing_mode = "direct_tax_unit"
                    direct_tax_unit = round(g_num, 2)
                elif (d_num is None or d_num == 0) and g_num is not None and g_num != 0:
                    pricing_mode = "direct_tax_unit"
                    direct_tax_unit = round(g_num, 2)
                elif (d_num is None or d_num == 0) and f_num is not None and f_num != 0:
                    pricing_mode = "direct_tax_unit"
                    direct_tax_unit = round(f_num * 1.06, 2)
                else:
                    pricing_mode = "lump_sum"
                    direct_untaxed = d_num or 0.0
            else:
                pricing_mode = "unit"
                unit_price = b_num or 0.0
                quantity = c_num or 0.0

            fee_type = _infer_fee_type(sec_type, item_a, f_formula if isinstance(f_formula, str) else None)

            monthly_data: dict[str, float] = {}
            for ym, (dcol, _rcol) in month_col_map.items():
                mv = _to_float(ws_val.cell(r, dcol).value)
                if mv is not None and mv != 0.0:
                    monthly_data[ym] = mv

            items.append(
                LineItem(
                    id=0,
                    section_id=0,
                    name=item_a,
                    fee_type=fee_type,
                    pricing_mode=pricing_mode,
                    unit_price=unit_price,
                    quantity=quantity,
                    direct_untaxed_total=direct_untaxed,
                    direct_tax_unit_price=direct_tax_unit,
                    remark=remark,
                    topic_no=topic_no,
                    sort_order=len(items),
                    monthly_data=monthly_data,
                )
            )
            r += 1

        sections.append(
            Section(
                id=0,
                contract_id=0,
                section_type=sec_type,
                title=sec_title,
                matrix_type=matrix,
                col_a_header=col_a_hdr,
                col_b_header=col_b_hdr,
                col_c_header=col_c_hdr,
                sort_order=len(sections),
                items=items,
                month_flags=month_flags,
            )
        )

    return Contract(
        id=0,
        workbook_id=workbook_id,
        sheet_name=sheet_name,
        sort_order=sort_order,
        client_name=client_name,
        contract_no=contract_no,
        is_package=is_package,
        pm_name=pm_name,
        project_name=project_name,
        status=infer_contract_status(sheet_name),
        discount_price=discount_price,
        tax_rate=0.06,
        months=months,
        subtotal_groups=subtotals,
        sections=sections,
    )


def import_excel_workbook(
    xlsx_path: Path,
    workbook_id: int,
    sheet_names: Optional[list[str]] = None,
    progress_cb: Optional[Callable[[int, int, str], None]] = None,
    should_cancel: Optional[Callable[[], bool]] = None,
) -> list[Contract]:
    """Import one or all sheets from an Excel workbook into Contract domain objects."""
    if progress_cb:
        progress_cb(0, max(1, len(sheet_names) if sheet_names is not None else 1), "正在打开 Excel 文件...")
    wb_val = openpyxl.load_workbook(str(xlsx_path), data_only=True)
    if should_cancel and should_cancel():
        wb_val.close()
        return []
    wb_f = openpyxl.load_workbook(str(xlsx_path), data_only=False)
    try:
        targets = sheet_names if sheet_names is not None else list(wb_val.sheetnames)
        valid_targets = [s for s in targets if s in wb_val.sheetnames]
        total = len(valid_targets)
        contracts: list[Contract] = []
        for idx, sname in enumerate(valid_targets):
            if should_cancel and should_cancel():
                break
            if progress_cb:
                progress_cb(idx + 1, total, f"正在解析 Sheet ({idx + 1}/{total}): {sname}")
            c = _parse_single_sheet(
                wb_val[sname], wb_f[sname], sname, workbook_id=workbook_id, sort_order=idx
            )
            contracts.append(c)
        return contracts
    finally:
        wb_val.close()
        wb_f.close()


# =============================================================================
# Exact-Style Multi-Sheet Exporter
# =============================================================================


class _StylePalette:
    """Clones exact cell styles directly from assets/template.xlsx (preserving theme1.xml)."""

    def __init__(self, tpl_ws: Worksheet):
        self.top_client = self._snap(tpl_ws["A1"])
        self.top_label = self._snap(tpl_ws["B1"])
        self.top_val = self._snap(tpl_ws["C1"])
        self.hdr_bold = self._snap(tpl_ws["A2"])
        self.hdr_val = self._snap(tpl_ws["B2"])
        self.hdr_money = self._snap(tpl_ws["F3"])
        self.hdr_topic = self._snap(tpl_ws["I3"])
        self.month_flag = self._snap(tpl_ws["J1"])
        self.month_ym = self._snap(tpl_ws["L2"])
        self.month_subhdr = self._snap(tpl_ws["J3"])
        self.data_text = self._snap(tpl_ws["A4"])
        self.data_num = self._snap(tpl_ws["B4"])
        self.data_remark = self._snap(tpl_ws["E4"])
        self.data_money = self._snap(tpl_ws["F6"])
        self.data_topic = self._snap(tpl_ws["I6"])
        self.sum_cell = self._snap(tpl_ws["A14"])
        self.sum_money = self._snap(tpl_ws["C14"], num_fmt="_ * #,##0.00_ ;_ * \\-#,##0.00_ ;_ * \"-\"??_ ;_ @_ ")
        self.bottom_label = self._snap(tpl_ws["A78"])
        self.bottom_money = self._snap(tpl_ws["B78"], num_fmt="_ * #,##0.00_ ;_ * \\-#,##0.00_ ;_ * \"-\"??_ ;_ @_ ")
        self.bottom_rate = self._snap(tpl_ws["B82"], num_fmt="0.0000")

        self.col_widths = {
            "A": 16.91,
            "B": 15.66,
            "C": 15.00,
            "D": 13.08,
            "E": 34.08,
            "F": 10.50,
            "G": 10.50,
            "H": 12.00,
            "I": 21.66,
        }

    @staticmethod
    def _snap(cell: Cell, num_fmt: Optional[str] = None) -> tuple:
        return (copy(cell._style), num_fmt)

    @staticmethod
    def apply(cell: Cell, style_spec: tuple) -> None:
        base_style, num_fmt = style_spec
        cell._style = copy(base_style)
        if num_fmt is not None:
            cell.number_format = num_fmt


def _estimate_row_height(texts_with_widths: list[tuple[str, float]], base_h: float = 19.5) -> float:
    max_lines = 1
    for txt, col_w in texts_with_widths:
        if not txt:
            continue
        # Rough CJK display width: non-ASCII counts ~1.8 chars, ASCII ~1.0
        eff_w = max(col_w - 2.0, 6.0)
        lines = 0
        for para in str(txt).split("\n"):
            disp_len = sum(1.85 if ord(ch) > 127 else 1.0 for ch in para)
            lines += max(1, math.ceil(disp_len / eff_w))
        if lines > max_lines:
            max_lines = lines
    return max(base_h, max_lines * 14.5 + 6.0)


def _excel_sum_expr(refs: list[str]) -> str:
    if not refs:
        return "0"
    if len(refs) == 1:
        return refs[0]
    return "+".join(refs)


def _write_month_flag_row(
    ws: Worksheet,
    row: int,
    slots,
    slot_cols: list[tuple[int, Optional[int]]],
    month_flags: dict[str, str],
    pal: _StylePalette,
) -> None:
    for slot, (c1, c2) in zip(slots, slot_cols):
        if slot.kind == "month":
            cell1 = ws.cell(row, c1, "是否提交系统")
            pal.apply(cell1, pal.month_flag)
            cell2 = ws.cell(row, c2, month_flags.get(slot.ym, ""))
            pal.apply(cell2, pal.month_flag)
        else:
            cell1 = ws.cell(row, c1, "")
            pal.apply(cell1, pal.month_flag)


def _write_month_header_rows(
    ws: Worksheet,
    ym_row: int,
    hdr_row: int,
    slots,
    slot_cols: list[tuple[int, Optional[int]]],
    pal: _StylePalette,
) -> None:
    for slot, (c1, c2) in zip(slots, slot_cols):
        if slot.kind == "month":
            cm1 = ws.cell(ym_row, c1, slot.ym)
            pal.apply(cm1, pal.month_ym)
            cm2 = ws.cell(ym_row, c2, "")
            pal.apply(cm2, pal.month_flag)

            ch1 = ws.cell(hdr_row, c1, "数据")
            pal.apply(ch1, pal.month_subhdr)
            ch2 = ws.cell(hdr_row, c2, "确认收入/结算金额（元）")
            pal.apply(ch2, pal.month_subhdr)
        else:
            cm1 = ws.cell(ym_row, c1, "")
            pal.apply(cm1, pal.month_flag)
            ch1 = ws.cell(hdr_row, c1, slot.group.name if slot.group else "合计")
            pal.apply(ch1, pal.month_subhdr)


def _write_contract_sheet(
    ws: Worksheet, contract: Contract, pal: _StylePalette
) -> None:
    slots = build_timeline_slots(contract.months, contract.subtotal_groups)
    slot_cols: list[tuple[int, Optional[int]]] = []
    month_col_map: dict[str, tuple[int, int]] = {}  # ym -> (data_col, rev_col)
    subtotal_col_map: dict[int, int] = {}  # group.id -> sub_col

    cur_col = 10  # J
    for slot in slots:
        if slot.kind == "month":
            slot_cols.append((cur_col, cur_col + 1))
            month_col_map[slot.ym] = (cur_col, cur_col + 1)
            cur_col += 2
        else:
            slot_cols.append((cur_col, None))
            if slot.group is not None:
                subtotal_col_map[slot.group.id] = cur_col
            cur_col += 1
    last_col = max(9, cur_col - 1)

    # Pre-compute row layout so formulas know exact discount row number!
    section_layouts: list[dict] = []
    r = 2
    for sec in contract.sections:
        title_row = r
        hdr_row = r + 1
        item_start = r + 2
        item_end = item_start + len(sec.items) - 1
        sum_hdr_row = item_start + len(sec.items)
        sum_svc_row = sum_hdr_row + 1
        sum_nonsvc_row = sum_hdr_row + 2
        section_layouts.append(
            {
                "sec": sec,
                "flag_row": title_row - 1,
                "title_row": title_row,
                "hdr_row": hdr_row,
                "item_start": item_start,
                "item_end": item_end,
                "sum_hdr_row": sum_hdr_row,
                "sum_svc_row": sum_svc_row,
                "sum_nonsvc_row": sum_nonsvc_row,
            }
        )
        r = sum_nonsvc_row + 1

    # Blank separator row, then bottom 5 rows
    r_svc_tot = r + 1
    r_nonsvc_tot = r + 2
    r_final_tot = r + 3
    r_disc_price = r + 4
    r_disc_rate = r + 5

    tax_rate = contract.tax_rate
    tax_mult = round(1.0 + tax_rate, 6)
    tax_pct_label = f"税({int(round(tax_rate * 100))}%)" if abs(tax_rate * 100 - round(tax_rate * 100)) < 1e-6 else f"税({tax_rate * 100:.2f}%)"

    # Row 1: Contract metadata (A1:I1)
    row1_data = [
        (1, contract.client_name, pal.top_client),
        (2, "合同号", pal.top_label),
        (3, contract.contract_no, pal.top_val),
        (4, "是否为打包合同", pal.top_label),
        (5, "是" if contract.is_package else "否", pal.top_val),
        (6, "PM:", pal.top_label),
        (7, contract.pm_name, pal.top_val),
        (8, "项目名称", pal.top_label),
        (9, contract.project_name, pal.top_val),
    ]
    for col, val, st in row1_data:
        c = ws.cell(1, col, val)
        pal.apply(c, st)
    ws.row_dimensions[1].height = _estimate_row_height(
        [(contract.client_name, 16.9), (contract.project_name, 21.6)], base_h=26.0
    )

    if section_layouts:
        _write_month_flag_row(
            ws, 1, slots, slot_cols, section_layouts[0]["sec"].month_flags, pal
        )

    # Write each section
    svc_e_refs: list[str] = []
    nonsvc_e_refs: list[str] = []
    ordered_months = list(contract.months)

    for s_idx, lay in enumerate(section_layouts):
        sec: Section = lay["sec"]
        t_row = lay["title_row"]
        h_row = lay["hdr_row"]

        # Section title row A..I
        for col in range(1, 10):
            pal.apply(ws.cell(t_row, col, ""), pal.hdr_val)
        if sec.section_type == "assay":
            ws.cell(t_row, 1, "检测指标")
            pal.apply(ws.cell(t_row, 1), pal.hdr_bold)
            ws.cell(t_row, 2, sec.title)
            ws.cell(t_row, 4, "基质类型")
            pal.apply(ws.cell(t_row, 4), pal.hdr_bold)
            ws.cell(t_row, 5, sec.matrix_type)
        else:
            ws.cell(t_row, 1, sec.title)
            pal.apply(ws.cell(t_row, 1), pal.hdr_bold)
        ws.row_dimensions[t_row].height = 24.0

        # Section table header row A..I
        hdr_cells = [
            (1, sec.col_a_header or "工作内容", pal.hdr_bold),
            (2, sec.col_b_header or "未税单价（元）", pal.hdr_bold),
            (3, sec.col_c_header or "数量", pal.hdr_bold),
            (4, "未税总价（元）", pal.hdr_bold),
            (5, "备注", pal.hdr_bold),
            (6, "折后单价", pal.hdr_money),
            (7, "折后单价\n(含税)", pal.hdr_money),
            (8, "折后总价\n（含税）", pal.hdr_money),
            (9, "专题号", pal.hdr_topic),
        ]
        for col, text, st in hdr_cells:
            cell = ws.cell(h_row, col, text)
            pal.apply(cell, st)
        ws.row_dimensions[h_row].height = 39.0

        # Month headers for this section
        _write_month_header_rows(ws, t_row, h_row, slots, slot_cols, pal)

        # Item rows
        sec_svc_d_refs: list[str] = []
        sec_nonsvc_d_refs: list[str] = []

        for i_idx, item in enumerate(sec.items):
            ir = lay["item_start"] + i_idx
            c_a = ws.cell(ir, 1, item.name)
            pal.apply(c_a, pal.data_text)

            if item.pricing_mode == "unit":
                c_b = ws.cell(ir, 2, item.unit_price)
                pal.apply(c_b, pal.data_num)
                c_c = ws.cell(ir, 3, item.quantity)
                pal.apply(c_c, pal.data_num)
                c_d = ws.cell(ir, 4, f"=ROUND(B{ir}*C{ir},2)")
                pal.apply(c_d, pal.data_money)
                if item.fee_type == "service":
                    c_f = ws.cell(ir, 6, f"=ROUND(B{ir}*$B${r_disc_rate},2)")
                else:
                    c_f = ws.cell(ir, 6, f"=ROUND(B{ir},2)")
                pal.apply(c_f, pal.data_money)
                c_g = ws.cell(ir, 7, f"=ROUND(F{ir}*{tax_mult},2)")
                pal.apply(c_g, pal.data_money)
                c_h = ws.cell(ir, 8, f"=ROUND(G{ir}*C{ir},2)")
                pal.apply(c_h, pal.data_money)
            elif item.pricing_mode == "direct_tax_unit":
                c_b = ws.cell(ir, 2, "-")
                pal.apply(c_b, pal.data_num)
                c_c = ws.cell(ir, 3, "-")
                pal.apply(c_c, pal.data_num)
                c_d = ws.cell(ir, 4, None)
                pal.apply(c_d, pal.data_money)
                c_f = ws.cell(ir, 6, None)
                pal.apply(c_f, pal.data_money)
                c_g = ws.cell(ir, 7, round(item.direct_tax_unit_price, 2))
                pal.apply(c_g, pal.data_money)
                c_h = ws.cell(ir, 8, None)
                pal.apply(c_h, pal.data_money)
            elif item.pricing_mode == "lump_sum":
                c_b = ws.cell(ir, 2, "-")
                pal.apply(c_b, pal.data_num)
                c_c = ws.cell(ir, 3, "-")
                pal.apply(c_c, pal.data_num)
                c_d = ws.cell(ir, 4, round(item.direct_untaxed_total, 2))
                pal.apply(c_d, pal.data_money)
                c_f = ws.cell(ir, 6, None)
                pal.apply(c_f, pal.data_money)
                c_g = ws.cell(ir, 7, None)
                pal.apply(c_g, pal.data_money)
                c_h = ws.cell(ir, 8, f"=ROUND(D{ir}*{tax_mult},2)")
                pal.apply(c_h, pal.data_money)
            else:  # actual
                c_b = ws.cell(ir, 2, "-")
                pal.apply(c_b, pal.data_num)
                c_c = ws.cell(ir, 3, "-")
                pal.apply(c_c, pal.data_num)
                c_d = ws.cell(ir, 4, "据实结算")
                pal.apply(c_d, pal.data_num)
                c_f = ws.cell(ir, 6, None)
                pal.apply(c_f, pal.data_money)
                c_g = ws.cell(ir, 7, None)
                pal.apply(c_g, pal.data_money)
                c_h = ws.cell(ir, 8, 0)
                pal.apply(c_h, pal.data_money)

            if item.pricing_mode in ("unit", "lump_sum"):
                if item.fee_type == "service":
                    sec_svc_d_refs.append(f"D{ir}")
                else:
                    sec_nonsvc_d_refs.append(f"D{ir}")

            c_e = ws.cell(ir, 5, item.remark)
            pal.apply(c_e, pal.data_remark)
            c_i = ws.cell(ir, 9, item.topic_no)
            pal.apply(c_i, pal.data_topic)

            # Monthly data + strict formula for revenue recognition
            prev_rev_refs: list[str] = []
            for ym in ordered_months:
                dcol, rcol = month_col_map[ym]
                d_let = get_column_letter(dcol)
                r_let = get_column_letter(rcol)
                m_val = item.monthly_data.get(ym, 0.0)
                cd = ws.cell(ir, dcol, m_val if m_val != 0 else None)
                pal.apply(cd, pal.data_num)

                if contract.is_package and item.pricing_mode != "direct_tax_unit":
                    if not prev_rev_refs:
                        rev_formula = f"=ROUND(MIN({d_let}{ir}*$G{ir},MAX(0,$H{ir})),2)"
                    else:
                        prev_sum = "+".join(prev_rev_refs)
                        rev_formula = f"=ROUND(MIN({d_let}{ir}*$G{ir},MAX(0,$H{ir}-({prev_sum}))),2)"
                else:
                    rev_formula = f"=ROUND({d_let}{ir}*$G{ir},2)"

                cr = ws.cell(ir, rcol, rev_formula)
                pal.apply(cr, pal.data_money)
                prev_rev_refs.append(f"{r_let}{ir}")

            # Subtotal group columns
            for g in contract.subtotal_groups:
                scol = subtotal_col_map.get(g.id)
                if scol is None:
                    continue
                g_refs = [
                    f"{get_column_letter(month_col_map[ym][1])}{ir}"
                    for ym in g.months
                    if ym in month_col_map
                ]
                sub_formula = f"=ROUND({_excel_sum_expr(g_refs)},2)" if g_refs else 0
                cs = ws.cell(ir, scol, sub_formula)
                pal.apply(cs, pal.data_money)

            ws.row_dimensions[ir].height = _estimate_row_height(
                [(item.name, 16.9), (item.remark, 34.0)], base_h=24.0
            )

        # Section summary rows (3 rows)
        sh_r = lay["sum_hdr_row"]
        ss_r = lay["sum_svc_row"]
        sn_r = lay["sum_nonsvc_row"]

        for r_sum in (sh_r, ss_r, sn_r):
            for col in range(1, 10):
                pal.apply(ws.cell(r_sum, col, ""), pal.sum_cell)
            ws.row_dimensions[r_sum].height = 22.0

        ws.cell(sh_r, 1, "费用汇总组成")
        ws.cell(sh_r, 3, "未税总价（元）")
        ws.cell(sh_r, 4, tax_pct_label)
        ws.cell(sh_r, 5, "含税总价（元）")

        ws.cell(ss_r, 1, "服务费")
        c_ss_c = ws.cell(ss_r, 3, f"=ROUND({_excel_sum_expr(sec_svc_d_refs)},2)" if sec_svc_d_refs else 0)
        pal.apply(c_ss_c, pal.sum_money)
        c_ss_d = ws.cell(ss_r, 4, f"=ROUND(C{ss_r}*{tax_rate},2)")
        pal.apply(c_ss_d, pal.sum_money)
        c_ss_e = ws.cell(ss_r, 5, f"=ROUND(C{ss_r}+D{ss_r},2)")
        pal.apply(c_ss_e, pal.sum_money)
        svc_e_refs.append(f"E{ss_r}")

        ws.cell(sn_r, 1, "非服务费")
        c_sn_c = ws.cell(sn_r, 3, f"=ROUND({_excel_sum_expr(sec_nonsvc_d_refs)},2)" if sec_nonsvc_d_refs else 0)
        pal.apply(c_sn_c, pal.sum_money)
        c_sn_d = ws.cell(sn_r, 4, f"=ROUND(C{sn_r}*{tax_rate},2)")
        pal.apply(c_sn_d, pal.sum_money)
        c_sn_e = ws.cell(sn_r, 5, f"=ROUND(C{sn_r}+D{sn_r},2)")
        pal.apply(c_sn_e, pal.sum_money)
        nonsvc_e_refs.append(f"E{sn_r}")

        # Right side of sn_r carries next section's "是否提交系统" row (exact demo.xlsx layout)
        if s_idx + 1 < len(section_layouts):
            ws.row_dimensions[sn_r].height = 26.0
            _write_month_flag_row(
                ws, sn_r, slots, slot_cols, section_layouts[s_idx + 1]["sec"].month_flags, pal
            )

    # Bottom contract summary rows
    comp = compute_contract(contract)
    dp_val = round(contract.discount_price, 2) if contract.discount_price is not None else round(comp.final_contract_total, 2)

    bottom_rows = [
        (r_svc_tot, "服务费总计", f"=ROUND({_excel_sum_expr(svc_e_refs)},2)" if svc_e_refs else 0, pal.bottom_money),
        (r_nonsvc_tot, "非服务费总计", f"=ROUND({_excel_sum_expr(nonsvc_e_refs)},2)" if nonsvc_e_refs else 0, pal.bottom_money),
        (r_final_tot, "最终合同总计", f"=ROUND(B{r_svc_tot}+B{r_nonsvc_tot},2)", pal.bottom_money),
        (r_disc_price, "优惠后总价", dp_val, pal.bottom_money),
        (
            r_disc_rate,
            "折扣系数",
            f"=IF(B{r_svc_tot}=0,1,(B{r_disc_price}-B{r_nonsvc_tot})/B{r_svc_tot})",
            pal.bottom_rate,
        ),
    ]
    for br, label, formula_or_val, val_st in bottom_rows:
        ca = ws.cell(br, 1, label)
        pal.apply(ca, pal.bottom_label)
        cb = ws.cell(br, 2, formula_or_val)
        pal.apply(cb, val_st)
        ws.row_dimensions[br].height = 22.0

    # Column widths
    for col_let, w in pal.col_widths.items():
        ws.column_dimensions[col_let].width = w
    for col_idx in range(10, last_col + 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = 11.2


def export_contracts_to_excel(
    contracts: list[Contract],
    dest_path: Path,
    progress_cb: Optional[Callable[[int, int, str], None]] = None,
    should_cancel: Optional[Callable[[], bool]] = None,
) -> bool:
    """Export one or multiple contracts into a styled multi-sheet Excel workbook.

    Returns True if saved, False if cancelled.
    """
    if not contracts:
        raise ValueError("没有可导出的合同")

    dest_path = Path(dest_path)
    if dest_path.suffix.lower() != ".xlsx":
        dest_path = dest_path.with_suffix(".xlsx")
    dest_path.parent.mkdir(parents=True, exist_ok=True)

    tpl_path = template_xlsx_path()
    wb = openpyxl.load_workbook(str(tpl_path))
    tpl_ws = wb.active
    tpl_ws.title = "__tpl_donor__"
    pal = _StylePalette(tpl_ws)

    total = len(contracts)
    used_names: set[str] = set()
    for idx, contract in enumerate(contracts, start=1):
        if should_cancel and should_cancel():
            wb.close()
            return False
        sname = _sanitize_sheet_name(contract.sheet_name or contract.contract_no or "Sheet", used_names)
        if progress_cb:
            progress_cb(idx, total, f"正在生成 Sheet ({idx}/{total}): {sname}")
        ws = wb.create_sheet(title=sname)
        _write_contract_sheet(ws, contract, pal)

    if should_cancel and should_cancel():
        wb.close()
        return False

    if progress_cb:
        progress_cb(total, total, f"正在保存文件到: {dest_path.name} ...")
    wb.remove(tpl_ws)
    wb.save(str(dest_path))
    wb.close()
    return True


def export_summary_table_to_excel(
    headers: list[str], rows: list[list], dest_path: Path, title: str = "跨合同汇总"
) -> None:
    """Export cross-contract summary report cleanly to Excel."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = title[:31]

    hdr_font = Font(name="等线", size=10, bold=True, color="000000")
    body_font = Font(name="等线", size=10)
    hdr_fill = PatternFill(start_color="D9E8D2", end_color="D9E8D2", fill_type="solid")
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for c_idx, h in enumerate(headers, start=1):
        cell = ws.cell(1, c_idx, h)
        cell.font = hdr_font
        cell.fill = hdr_fill
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 28

    for r_idx, r_data in enumerate(rows, start=2):
        for c_idx, val in enumerate(r_data, start=1):
            cell = ws.cell(r_idx, c_idx, val)
            cell.font = body_font
            cell.border = border
            if isinstance(val, (int, float)):
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[r_idx].height = 21

    for c_idx, h in enumerate(headers, start=1):
        max_len = max([len(str(h))] + [len(str(r[c_idx - 1])) for r in rows[:200]]) if rows else len(str(h))
        ws.column_dimensions[get_column_letter(c_idx)].width = min(max(max_len * 1.5 + 4, 12), 42)

    wb.save(str(dest_path))
    wb.close()
