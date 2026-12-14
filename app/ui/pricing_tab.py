"""Tab 1: Contract Quotation & Line Items editor with live formula recalculation."""
from __future__ import annotations

from typing import Callable, Optional

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QBrush, QColor, QFont
from PySide6.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMenu,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from app.calculator import compute_contract
from app.database import Database
from app.models import (
    Contract,
    FEE_TYPE_LABELS,
    LineItem,
    PRICING_MODE_LABELS,
    SECTION_TYPE_LABELS,
    Section,
)
from app.ui.dialogs import LineItemEditDialog, SectionEditDialog


COL_NAME = 0
COL_FEE = 1
COL_MODE = 2
COL_UNIT = 3
COL_QTY = 4
COL_UNTAXED = 5
COL_DISC_F = 6
COL_DISC_G = 7
COL_DISC_H = 8
COL_TOPIC = 9
COL_REMARK = 10

HEADERS = [
    "工作内容 / 项目",
    "费用性质",
    "计价模式",
    "未税单价(B)",
    "数量(C)",
    "未税总价(D)",
    "折后单价(F)",
    "折后含税单价(G)",
    "折后总价含税(H)",
    "专题号(I)",
    "备注(E)",
]


def _fmt_money(v: Optional[float]) -> str:
    if v is None:
        return ""
    return f"{v:,.2f}"


def _fuzzy_match(query: str, text: str) -> bool:
    """Case-insensitive fuzzy matcher supporting substring, multi-token AND, and subsequence match."""
    q = query.strip().lower()
    if not q:
        return False
    t = (text or "").lower()
    if not t:
        return False
    for tok in q.split():
        if tok in t:
            continue
        it = iter(t)
        if not all(ch in it for ch in tok):
            return False
    return True


class PricingTab(QWidget):
    data_changed = Signal()

    def __init__(
        self,
        db: Database,
        record_undo: Optional[Callable[[int, str], None]] = None,
        parent: Optional[QWidget] = None,
    ):
        super().__init__(parent)
        self.db = db
        self._record_undo = record_undo
        self.contract: Optional[Contract] = None
        self._row_meta: list[dict] = []  # {"kind": "section"|"item"|"summary", "section": ..., "item": ...}
        self._matched_rows: list[int] = []
        self._match_cursor: int = -1
        self._updating = False

        layout = QVBoxLayout(self)
        layout.setContentsMargins(10, 10, 10, 10)
        layout.setSpacing(8)

        # Toolbar
        tb = QHBoxLayout()
        self.add_sec_btn = QPushButton("+ 新增费用模块")
        self.add_item_btn = QPushButton("+ 新增明细行")
        self.edit_btn = QPushButton("编辑选中项")
        self.del_btn = QPushButton("删除选中项")
        self.del_btn.setProperty("class", "danger")
        self.up_sec_btn = QPushButton("模块上移")
        self.dn_sec_btn = QPushButton("模块下移")

        self.add_sec_btn.clicked.connect(self._add_section)
        self.add_item_btn.clicked.connect(self._add_item)
        self.edit_btn.clicked.connect(self._edit_selected)
        self.del_btn.clicked.connect(self._delete_selected)
        self.up_sec_btn.clicked.connect(lambda: self._move_section(-1))
        self.dn_sec_btn.clicked.connect(lambda: self._move_section(1))

        for b in (
            self.add_sec_btn,
            self.add_item_btn,
            self.edit_btn,
            self.del_btn,
            self.up_sec_btn,
            self.dn_sec_btn,
        ):
            tb.addWidget(b)
        tb.addStretch()
        hint = QLabel("提示：双击单元格可直接修改单价/数量/专题号/备注；右键可快速切换“服务费/非服务费”")
        hint.setStyleSheet("color: #64748B; font-size: 12px;")
        tb.addWidget(hint)
        layout.addLayout(tb)

        # Fuzzy Search Bar
        search_bar = QHBoxLayout()
        search_bar.setSpacing(6)
        self.search_edit = QLineEdit()
        self.search_edit.setPlaceholderText("🔍 模糊查询：工作内容 / 专题号 / 备注 / 模块名 / 单价（支持空格多关键词与跳字模糊匹配）...")
        self.search_edit.setClearButtonEnabled(True)
        self.search_edit.textChanged.connect(self._on_search_changed)
        self.search_edit.returnPressed.connect(lambda: self._jump_match(1))

        self.only_match_chk = QCheckBox("仅显示匹配行")
        self.only_match_chk.toggled.connect(self._on_search_changed)

        self.prev_match_btn = QPushButton("↑ 上一个")
        self.next_match_btn = QPushButton("↓ 下一个")
        self.prev_match_btn.clicked.connect(lambda: self._jump_match(-1))
        self.next_match_btn.clicked.connect(lambda: self._jump_match(1))

        self.match_count_lbl = QLabel("")
        self.match_count_lbl.setStyleSheet("font-weight: 600; color: #DC2626; min-width: 80px;")

        search_bar.addWidget(QLabel("模糊查询:"))
        search_bar.addWidget(self.search_edit, 1)
        search_bar.addWidget(self.only_match_chk)
        search_bar.addWidget(self.prev_match_btn)
        search_bar.addWidget(self.next_match_btn)
        search_bar.addWidget(self.match_count_lbl)
        layout.addLayout(search_bar)

        # Main Table
        self.table = QTableWidget(0, len(HEADERS))
        self.table.setHorizontalHeaderLabels(HEADERS)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SingleSelection)
        self.table.verticalHeader().setVisible(False)
        self.table.setWordWrap(True)
        self.table.setContextMenuPolicy(Qt.CustomContextMenu)
        self.table.customContextMenuRequested.connect(self._show_context_menu)
        self.table.cellChanged.connect(self._on_cell_changed)
        self.table.cellDoubleClicked.connect(self._on_cell_double_clicked)

        hdr = self.table.horizontalHeader()
        hdr.setSectionResizeMode(QHeaderView.Interactive)
        col_widths = [210, 76, 88, 92, 72, 105, 92, 108, 112, 125, 260]
        for idx, w in enumerate(col_widths):
            self.table.setColumnWidth(idx, w)
        hdr.setStretchLastSection(True)
        layout.addWidget(self.table, 1)

        # Bottom summary strip
        summary_frame = QFrame()
        summary_frame.setProperty("class", "card")
        s_lay = QHBoxLayout(summary_frame)
        s_lay.setContentsMargins(14, 8, 14, 8)
        self.lbl_svc = QLabel("服务费总计(含税): -")
        self.lbl_nonsvc = QLabel("非服务费总计(含税): -")
        self.lbl_final = QLabel("最终合同总计: -")
        self.lbl_rate = QLabel("折扣系数: -")
        self.lbl_h_sum = QLabel("折后含税合计(ΣH): -")
        for lbl in (self.lbl_svc, self.lbl_nonsvc, self.lbl_final, self.lbl_rate, self.lbl_h_sum):
            lbl.setStyleSheet("font-weight: 600; color: #1E293B; padding-right: 12px;")
            s_lay.addWidget(lbl)
        s_lay.addStretch()
        layout.addWidget(summary_frame)

    def set_contract(self, contract: Optional[Contract]) -> None:
        self.contract = contract
        self._render()

    def _render(self) -> None:
        self._updating = True
        self.table.blockSignals(True)
        scroll_pos = self.table.verticalScrollBar().value()
        self.table.clearSpans()
        self.table.setRowCount(0)
        self._row_meta.clear()
        self._matched_rows.clear()

        query = self.search_edit.text().strip()
        only_match = self.only_match_chk.isChecked() and bool(query)

        if not self.contract:
            self._update_match_ui(query)
            self.table.blockSignals(False)
            self._updating = False
            return

        comp = compute_contract(self.contract)
        bold_font = QFont()
        bold_font.setBold(True)
        sec_bg = QBrush(QColor("#E2EFDA"))
        sum_bg = QBrush(QColor("#F3F8F0"))
        ro_fg = QBrush(QColor("#334155"))
        non_svc_fg = QBrush(QColor("#B45309"))
        svc_fg = QBrush(QColor("#166534"))
        match_red_fg = QBrush(QColor("#DC2626"))
        match_row_bg = QBrush(QColor("#FEF2F2"))

        for sec in self.contract.sections:
            sec_comp = comp.sections[sec.id]
            type_label = SECTION_TYPE_LABELS.get(sec.section_type, sec.section_type)
            banner = f"【{type_label}】 {sec.title}"
            if sec.section_type == "assay" and sec.matrix_type:
                banner += f"    |    基质类型：{sec.matrix_type}"
            sec_matched = bool(query) and _fuzzy_match(query, banner)

            item_match_flags: list[bool] = []
            for item in sec.items:
                if not query:
                    item_match_flags.append(False)
                    continue
                ci = sec_comp.items[item.id]
                combined = " ".join(
                    [
                        item.name,
                        FEE_TYPE_LABELS.get(item.fee_type, ""),
                        PRICING_MODE_LABELS.get(item.pricing_mode, ""),
                        f"{item.unit_price:.2f}" if item.pricing_mode == "unit" else "",
                        f"{item.quantity:g}" if item.pricing_mode == "unit" else "",
                        _fmt_money(ci.untaxed_total),
                        item.topic_no,
                        item.remark,
                    ]
                )
                item_match_flags.append(_fuzzy_match(query, combined))

            if only_match and not sec_matched and not any(item_match_flags):
                continue

            # 1) Section Header Row
            r = self.table.rowCount()
            self.table.insertRow(r)
            self._row_meta.append({"kind": "section", "section": sec})
            self.table.setSpan(r, 0, 1, len(HEADERS))
            it = QTableWidgetItem(banner)
            it.setFont(bold_font)
            it.setBackground(sec_bg)
            if sec_matched:
                it.setForeground(match_red_fg)
                self._matched_rows.append(r)
            it.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
            self.table.setItem(r, 0, it)
            self.table.setRowHeight(r, 30)

            # 2) Line Item Rows
            for item, is_item_match in zip(sec.items, item_match_flags):
                if only_match and not is_item_match and not sec_matched:
                    continue
                ci = sec_comp.items[item.id]
                r = self.table.rowCount()
                self.table.insertRow(r)
                self._row_meta.append({"kind": "item", "section": sec, "item": item})

                # Col 0: Name (editable)
                c0 = QTableWidgetItem(item.name)
                self.table.setItem(r, COL_NAME, c0)

                # Col 1: Fee type (read-only badge, double-click/right-click to toggle)
                c1 = QTableWidgetItem(FEE_TYPE_LABELS.get(item.fee_type, item.fee_type))
                c1.setTextAlignment(Qt.AlignCenter)
                c1.setForeground(svc_fg if item.fee_type == "service" else non_svc_fg)
                c1.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
                self.table.setItem(r, COL_FEE, c1)

                # Col 2: Pricing mode (read-only, edit via dialog)
                c2 = QTableWidgetItem(PRICING_MODE_LABELS.get(item.pricing_mode, item.pricing_mode))
                c2.setTextAlignment(Qt.AlignCenter)
                c2.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
                self.table.setItem(r, COL_MODE, c2)

                # Col 3 & 4: Unit price & Quantity
                if item.pricing_mode == "unit":
                    c3 = QTableWidgetItem(f"{item.unit_price:.2f}")
                    c3.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                    c4 = QTableWidgetItem(f"{item.quantity:g}")
                    c4.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                else:
                    c3 = QTableWidgetItem("-")
                    c3.setTextAlignment(Qt.AlignCenter)
                    c3.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
                    c4 = QTableWidgetItem("-")
                    c4.setTextAlignment(Qt.AlignCenter)
                    c4.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
                self.table.setItem(r, COL_UNIT, c3)
                self.table.setItem(r, COL_QTY, c4)

                # Col 5: Untaxed total D
                if item.pricing_mode == "actual":
                    c5 = QTableWidgetItem("据实结算")
                    c5.setTextAlignment(Qt.AlignCenter)
                    c5.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
                elif item.pricing_mode == "direct_tax_unit":
                    c5 = QTableWidgetItem("-")
                    c5.setTextAlignment(Qt.AlignCenter)
                    c5.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
                elif item.pricing_mode == "lump_sum":
                    c5 = QTableWidgetItem(f"{item.direct_untaxed_total:.2f}")
                    c5.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                else:
                    c5 = QTableWidgetItem(_fmt_money(ci.untaxed_total))
                    c5.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                    c5.setForeground(ro_fg)
                    c5.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
                self.table.setItem(r, COL_UNTAXED, c5)

                # Col 6, 7, 8: F, G, H (G is inline-editable for direct_tax_unit mode!)
                for col_idx, val in (
                    (COL_DISC_F, ci.discounted_unit_price),
                    (COL_DISC_G, ci.discounted_tax_unit_price),
                    (COL_DISC_H, None if item.pricing_mode == "direct_tax_unit" else ci.discounted_tax_total),
                ):
                    if col_idx == COL_DISC_G and item.pricing_mode == "direct_tax_unit":
                        cell = QTableWidgetItem(f"{item.direct_tax_unit_price:.2f}")
                        cell.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                        cell.setToolTip("直接含税单价(G)：可直接双击修改，月度收入 = 数据 × G")
                    else:
                        cell = QTableWidgetItem("-" if (col_idx == COL_DISC_H and item.pricing_mode == "direct_tax_unit") else _fmt_money(val))
                        cell.setTextAlignment(
                            Qt.AlignCenter if (col_idx == COL_DISC_H and item.pricing_mode == "direct_tax_unit") else (Qt.AlignRight | Qt.AlignVCenter)
                        )
                        cell.setForeground(ro_fg)
                        if col_idx == COL_DISC_H and val and val > 0:
                            cell.setFont(bold_font)
                        cell.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
                    self.table.setItem(r, col_idx, cell)

                # Col 9: Topic No (editable)
                c9 = QTableWidgetItem(item.topic_no)
                self.table.setItem(r, COL_TOPIC, c9)

                # Col 10: Remark (editable)
                c10 = QTableWidgetItem(item.remark)
                c10.setToolTip(item.remark)
                self.table.setItem(r, COL_REMARK, c10)
                self.table.setRowHeight(r, 28)

                # Apply red highlight to fuzzy-matched rows
                if is_item_match:
                    self._matched_rows.append(r)
                    for col_i in range(len(HEADERS)):
                        cell = self.table.item(r, col_i)
                        if cell is not None:
                            cell.setForeground(match_red_fg)
                            cell.setBackground(match_row_bg)
                            if _fuzzy_match(query, cell.text()):
                                cell.setFont(bold_font)

            # 3) Section Summary Rows (服务费 & 非服务费)
            if not only_match:
                tax_pct = f"{self.contract.tax_rate * 100:.0f}%"
                for label, u, tx, total in (
                    ("小计 · 服务费", sec_comp.service_untaxed, sec_comp.service_tax, sec_comp.service_taxed),
                    ("小计 · 非服务费", sec_comp.non_service_untaxed, sec_comp.non_service_tax, sec_comp.non_service_taxed),
                ):
                    r = self.table.rowCount()
                    self.table.insertRow(r)
                    self._row_meta.append({"kind": "summary", "section": sec})
                    vals = [
                        label,
                        "",
                        "",
                        "",
                        "未税:",
                        _fmt_money(u),
                        f"税({tax_pct}):",
                        _fmt_money(tx),
                        f"含税: {_fmt_money(total)}",
                        "",
                        "",
                    ]
                    for c_idx, txt in enumerate(vals):
                        cell = QTableWidgetItem(txt)
                        cell.setBackground(sum_bg)
                        cell.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
                        if c_idx in (0, 8):
                            cell.setFont(bold_font)
                        if c_idx in (4, 5, 6, 7, 8):
                            cell.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                        self.table.setItem(r, c_idx, cell)
                    self.table.setRowHeight(r, 25)

        # Update bottom strip
        self.lbl_svc.setText(f"服务费总计(含税): ¥{comp.service_total_taxed:,.2f}")
        self.lbl_nonsvc.setText(f"非服务费总计(含税): ¥{comp.non_service_total_taxed:,.2f}")
        self.lbl_final.setText(f"最终合同总计: ¥{comp.final_contract_total:,.2f}")
        self.lbl_rate.setText(f"折扣系数: {comp.discount_rate:.4f}")
        self.lbl_h_sum.setText(f"折后含税合计(ΣH): ¥{comp.discounted_h_total:,.2f}")

        self._update_match_ui(query)
        self.table.verticalScrollBar().setValue(scroll_pos)
        self.table.blockSignals(False)
        self._updating = False

    def _update_match_ui(self, query: str) -> None:
        has_matches = bool(self._matched_rows)
        self.prev_match_btn.setEnabled(has_matches)
        self.next_match_btn.setEnabled(has_matches)
        if not query:
            self.match_count_lbl.setText("")
        elif has_matches:
            self.match_count_lbl.setStyleSheet("font-weight: 600; color: #DC2626; min-width: 80px;")
            self.match_count_lbl.setText(f"匹配 {len(self._matched_rows)} 项")
        else:
            self.match_count_lbl.setStyleSheet("font-weight: 600; color: #64748B; min-width: 80px;")
            self.match_count_lbl.setText("无匹配")

    def _on_search_changed(self) -> None:
        self._match_cursor = -1
        self._render()
        if self._matched_rows:
            self._match_cursor = 0
            first_row = self._matched_rows[0]
            self.table.scrollToItem(
                self.table.item(first_row, 0), QAbstractItemView.PositionAtCenter
            )

    def _jump_match(self, step: int) -> None:
        if not self._matched_rows:
            return
        if self._match_cursor < 0:
            self._match_cursor = 0
        else:
            self._match_cursor = (self._match_cursor + step) % len(self._matched_rows)
        target_row = self._matched_rows[self._match_cursor]
        self.table.selectRow(target_row)
        self.table.scrollToItem(
            self.table.item(target_row, 0), QAbstractItemView.PositionAtCenter
        )
        self.match_count_lbl.setText(
            f"第 {self._match_cursor + 1}/{len(self._matched_rows)} 项"
        )

    def _current_meta(self) -> Optional[dict]:
        r = self.table.currentRow()
        if 0 <= r < len(self._row_meta):
            return self._row_meta[r]
        return None

    def _on_cell_changed(self, row: int, col: int) -> None:
        if self._updating or not self.contract or row >= len(self._row_meta):
            return
        meta = self._row_meta[row]
        if meta["kind"] != "item":
            return
        item: LineItem = meta["item"]
        txt = (self.table.item(row, col).text() or "").strip()

        try:
            col_desc = ""
            if col == COL_NAME:
                new_val = txt or item.name
                if new_val == item.name:
                    return
                col_desc = f"修改名称「{item.name}」"
                item.name = new_val
            elif col == COL_UNIT and item.pricing_mode == "unit":
                new_val = max(0.0, float(txt.replace(",", "") or 0))
                if new_val == item.unit_price:
                    return
                col_desc = f"修改「{item.name}」未税单价"
                item.unit_price = new_val
            elif col == COL_QTY and item.pricing_mode == "unit":
                new_val = max(0.0, float(txt.replace(",", "") or 0))
                if new_val == item.quantity:
                    return
                col_desc = f"修改「{item.name}」数量"
                item.quantity = new_val
            elif col == COL_UNTAXED and item.pricing_mode == "lump_sum":
                new_val = max(0.0, float(txt.replace(",", "") or 0))
                if new_val == item.direct_untaxed_total:
                    return
                col_desc = f"修改「{item.name}」未税总价"
                item.direct_untaxed_total = new_val
            elif col == COL_DISC_G and item.pricing_mode == "direct_tax_unit":
                new_val = max(0.0, float(txt.replace(",", "") or 0))
                if new_val == item.direct_tax_unit_price:
                    return
                col_desc = f"修改「{item.name}」折后含税单价(G)"
                item.direct_tax_unit_price = new_val
            elif col == COL_TOPIC:
                if txt == item.topic_no:
                    return
                col_desc = f"修改「{item.name}」专题号"
                item.topic_no = txt
            elif col == COL_REMARK:
                if txt == item.remark:
                    return
                col_desc = f"修改「{item.name}」备注"
                item.remark = txt
            else:
                return
        except ValueError:
            QMessageBox.warning(self, "输入无效", "请输入有效的数字。")
            self._render()
            return

        if self._record_undo and self.contract:
            self._record_undo(self.contract.id, col_desc)
        self.db.update_line_item(item)
        self.data_changed.emit()

    def _on_cell_double_clicked(self, row: int, col: int) -> None:
        if row >= len(self._row_meta):
            return
        meta = self._row_meta[row]
        if meta["kind"] == "section":
            self._edit_section(meta["section"])
        elif meta["kind"] == "item" and col in (COL_FEE, COL_MODE):
            self._edit_item(meta["item"])

    def _show_context_menu(self, pos) -> None:
        if not self.contract:
            return
        row = self.table.rowAt(pos.y())
        menu = QMenu(self)
        if 0 <= row < len(self._row_meta):
            meta = self._row_meta[row]
            if meta["kind"] == "item":
                item: LineItem = meta["item"]
                sec: Section = meta["section"]
                toggle_label = (
                    "切换为【非服务费（不打折）】"
                    if item.fee_type == "service"
                    else "切换为【服务费（参与打折）】"
                )
                act_toggle = menu.addAction(toggle_label)
                act_edit = menu.addAction("编辑该明细行...")
                act_add = menu.addAction("在此模块新增明细行...")
                menu.addSeparator()
                act_del = menu.addAction("删除该明细行")

                chosen = menu.exec(self.table.viewport().mapToGlobal(pos))
                if chosen == act_toggle:
                    if self._record_undo and self.contract:
                        self._record_undo(self.contract.id, f"切换「{item.name}」费用性质")
                    item.fee_type = "non_service" if item.fee_type == "service" else "service"
                    self.db.update_line_item(item)
                    self.data_changed.emit()
                elif chosen == act_edit:
                    self._edit_item(item)
                elif chosen == act_add:
                    self._add_item_to_section(sec)
                elif chosen == act_del:
                    self._delete_item(item)
            elif meta["kind"] in ("section", "summary"):
                sec = meta["section"]
                act_add = menu.addAction("在此模块新增明细行...")
                act_edit = menu.addAction("编辑此费用模块...")
                act_del = menu.addAction("删除此费用模块")
                chosen = menu.exec(self.table.viewport().mapToGlobal(pos))
                if chosen == act_add:
                    self._add_item_to_section(sec)
                elif chosen == act_edit:
                    self._edit_section(sec)
                elif chosen == act_del:
                    self._delete_section(sec)

    def _add_section(self) -> None:
        if not self.contract:
            return
        dlg = SectionEditDialog(None, self)
        if dlg.exec():
            sec = dlg.to_section(self.contract.id)
            if self._record_undo:
                self._record_undo(self.contract.id, f"新增模块「{sec.title}」")
            self.db.add_section(sec)
            self.data_changed.emit()

    def _edit_section(self, sec: Section) -> None:
        dlg = SectionEditDialog(sec, self)
        if dlg.exec():
            if self._record_undo and self.contract:
                self._record_undo(self.contract.id, f"编辑模块「{sec.title}」")
            self.db.update_section(dlg.to_section(sec.contract_id))
            self.data_changed.emit()

    def _delete_section(self, sec: Section) -> None:
        ans = QMessageBox.question(
            self,
            "确认删除",
            f"确定删除模块「{sec.title}」及其下所有明细和月度确认数据吗？",
        )
        if ans == QMessageBox.Yes:
            if self._record_undo and self.contract:
                self._record_undo(self.contract.id, f"删除模块「{sec.title}」")
            self.db.delete_section(sec.id)
            self.data_changed.emit()

    def _add_item(self) -> None:
        if not self.contract or not self.contract.sections:
            QMessageBox.information(self, "提示", "请先新增至少一个费用模块。")
            return
        meta = self._current_meta()
        sec = meta["section"] if meta else self.contract.sections[0]
        self._add_item_to_section(sec)

    def _add_item_to_section(self, sec: Section) -> None:
        dlg = LineItemEditDialog(None, self)
        if dlg.exec():
            new_item = dlg.to_item(sec.id)
            if self._record_undo and self.contract:
                self._record_undo(self.contract.id, f"新增明细「{new_item.name}」")
            self.db.add_line_item(new_item)
            self.data_changed.emit()

    def _edit_item(self, item: LineItem) -> None:
        dlg = LineItemEditDialog(item, self)
        if dlg.exec():
            if self._record_undo and self.contract:
                self._record_undo(self.contract.id, f"编辑明细「{item.name}」")
            self.db.update_line_item(dlg.to_item(item.section_id))
            self.data_changed.emit()

    def _delete_item(self, item: LineItem) -> None:
        ans = QMessageBox.question(
            self, "确认删除", f"确定删除明细项「{item.name}」吗？"
        )
        if ans == QMessageBox.Yes:
            if self._record_undo and self.contract:
                self._record_undo(self.contract.id, f"删除明细「{item.name}」")
            self.db.delete_line_item(item.id)
            self.data_changed.emit()

    def _edit_selected(self) -> None:
        meta = self._current_meta()
        if not meta:
            return
        if meta["kind"] == "item":
            self._edit_item(meta["item"])
        else:
            self._edit_section(meta["section"])

    def _delete_selected(self) -> None:
        meta = self._current_meta()
        if not meta:
            return
        if meta["kind"] == "item":
            self._delete_item(meta["item"])
        else:
            self._delete_section(meta["section"])

    def _move_section(self, direction: int) -> None:
        if not self.contract:
            return
        meta = self._current_meta()
        if not meta:
            return
        if self._record_undo:
            self._record_undo(self.contract.id, f"调整模块「{meta['section'].title}」顺序")
        self.db.move_section(self.contract.id, meta["section"].id, direction)
        self.data_changed.emit()
