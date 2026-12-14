"""Tab 2: Monthly Revenue Recognition Matrix with Frozen First 7 Columns & Excel-like In-Place Editing."""
from __future__ import annotations

from typing import Callable, Optional

from PySide6.QtCore import QEvent, Qt, Signal
from PySide6.QtGui import QBrush, QColor, QFont, QKeyEvent
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QCheckBox,
    QComboBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMenu,
    QMessageBox,
    QPushButton,
    QSplitter,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from app.calculator import build_timeline_slots, compute_contract
from app.database import Database
from app.models import Contract, LineItem, Section, SubtotalGroup
from app.ui.dialogs import QuickAddMonthsDialog, TimelineSubtotalDialog


FIXED_HEADERS = [
    "所属模块",
    "工作内容",
    "专题号",
    "含税折后单价(G)",
    "合同折后总价(H)",
    "累计已确认",
    "剩余待确认",
]
FIXED_COUNT = len(FIXED_HEADERS)
COL_TOPIC_IDX = 2
COL_G_IDX = 3
COL_REC_IDX = 5
COL_REM_IDX = 6

HEADER_HEIGHT = 44
ROW_H_SECTION = 28
ROW_H_ITEM = 27
ROW_H_TOTAL = 30


def _fmt_money(v: Optional[float]) -> str:
    if v is None:
        return "-"
    return f"{v:,.2f}"


def _fuzzy_match(query: str, text: str) -> bool:
    """Case-insensitive fuzzy matcher supporting substring, multi-token AND, and subsequence match."""
    q = query.strip().lower()
    if not q:
        return True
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


class _EditableMatrixTable(QTableWidget):
    """QTableWidget with Delete-to-clear and Ctrl+V multi-row paste support."""

    delete_requested = Signal()
    paste_requested = Signal()

    def keyPressEvent(self, event: QKeyEvent) -> None:
        if event.key() in (Qt.Key_Delete, Qt.Key_Backspace) and self.state() != QAbstractItemView.EditingState:
            self.delete_requested.emit()
            return
        if (event.modifiers() & Qt.ControlModifier) and event.key() == Qt.Key_V and self.state() != QAbstractItemView.EditingState:
            self.paste_requested.emit()
            return
        super().keyPressEvent(event)


class RevenueTab(QWidget):
    # Full structural reload (months/subtotals changed)
    data_changed = Signal()
    # Fast in-place value update (keeps scroll position & cursor focus intact)
    values_updated = Signal()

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
        self._updating = False
        self._syncing_scroll = False
        self._syncing_sel = False
        self._row_meta: list[dict] = []
        self._col_meta: list[dict] = []  # index corresponds to scroll_table col

        layout = QVBoxLayout(self)
        layout.setContentsMargins(10, 10, 10, 10)
        layout.setSpacing(8)

        # Toolbar
        tb = QHBoxLayout()
        self.active_only_chk = QCheckBox("仅显示有效项（合同数量>0 或 已有确认数据）")
        self.active_only_chk.setChecked(True)
        self.active_only_chk.toggled.connect(self._render)

        self.year_combo = QComboBox()
        self.year_combo.currentIndexChanged.connect(self._render)

        self.add_month_btn = QPushButton("+ 添加月份")
        self.add_month_btn.setProperty("class", "primary")
        self.add_month_btn.clicked.connect(self._quick_add_months)

        self.config_btn = QPushButton("⚙ 配置月份与分组合计列")
        self.config_btn.clicked.connect(self._open_timeline_config)

        self.policy_badge = QLabel("")
        tb.addWidget(self.active_only_chk)
        tb.addSpacing(12)
        tb.addWidget(QLabel("年份筛选:"))
        tb.addWidget(self.year_combo)
        tb.addSpacing(12)
        tb.addWidget(self.add_month_btn)
        tb.addWidget(self.config_btn)
        tb.addStretch()
        tb.addWidget(self.policy_badge)
        layout.addLayout(tb)

        # Fuzzy Search Bar (shows matching rows only)
        search_bar = QHBoxLayout()
        search_bar.setSpacing(6)
        self.search_edit = QLineEdit()
        self.search_edit.setPlaceholderText(
            "🔍 模糊搜索：所属模块 / 基质 / 工作内容 / 专题号（仅显示命中行，支持空格多关键词与跳字匹配）..."
        )
        self.search_edit.setClearButtonEnabled(True)
        self.search_edit.textChanged.connect(self._render)
        self.match_count_lbl = QLabel("")
        self.match_count_lbl.setStyleSheet("font-weight: 600; color: #DC2626;")
        search_bar.addWidget(QLabel("模糊搜索:"))
        search_bar.addWidget(self.search_edit, 1)
        search_bar.addWidget(self.match_count_lbl)
        layout.addLayout(search_bar)

        tip = QLabel(
            "操作提示：前 7 列已锁定；在【数据】格输入数量自动按公式算收入，也可直接双击【确认收入】格手填总价（红底飘红表示当前值与公式试算不一致，保留表格/手填原值且不影响操作；清空或右键可恢复公式）。"
        )
        tip.setStyleSheet("color: #64748B; font-size: 12px;")
        layout.addWidget(tip)

        # Dual-table Frozen Panes Container (Left 7 frozen cols | Right scrollable months)
        self.splitter = QSplitter(Qt.Horizontal)
        self.splitter.setHandleWidth(4)
        self.splitter.setStyleSheet(
            "QSplitter::handle { background-color: #CBD5E1; } QSplitter::handle:hover { background-color: #1F7A4C; }"
        )

        # Left Frozen Table (7 columns)
        self.frozen_table = QTableWidget(0, FIXED_COUNT)
        self.frozen_table.setHorizontalHeaderLabels(FIXED_HEADERS)
        self.frozen_table.verticalHeader().setVisible(False)
        self.frozen_table.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.frozen_table.setHorizontalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        self.frozen_table.setVerticalScrollMode(QAbstractItemView.ScrollPerPixel)
        self.frozen_table.setHorizontalScrollMode(QAbstractItemView.ScrollPerPixel)
        self.frozen_table.setSelectionBehavior(QAbstractItemView.SelectItems)
        self.frozen_table.setEditTriggers(
            QAbstractItemView.DoubleClicked | QAbstractItemView.EditKeyPressed
        )
        self.frozen_table.horizontalHeader().setFixedHeight(HEADER_HEIGHT)
        self.frozen_table.horizontalHeader().setSectionResizeMode(QHeaderView.Interactive)
        self.frozen_table.setStyleSheet(
            "QTableWidget { border-top-right-radius: 0px; border-bottom-right-radius: 0px; border-right: 0px; }"
        )
        fixed_widths = [130, 155, 110, 96, 102, 94, 94]
        for i, w in enumerate(fixed_widths):
            self.frozen_table.setColumnWidth(i, w)

        # Right Scrollable Matrix Table (Monthly Data / Revenue / Subtotals)
        self.scroll_table = _EditableMatrixTable(0, 0)
        self.scroll_table.verticalHeader().setVisible(False)
        self.scroll_table.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        self.scroll_table.setHorizontalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        self.scroll_table.setVerticalScrollMode(QAbstractItemView.ScrollPerPixel)
        self.scroll_table.setHorizontalScrollMode(QAbstractItemView.ScrollPerPixel)
        self.scroll_table.setSelectionBehavior(QAbstractItemView.SelectItems)
        self.scroll_table.setEditTriggers(
            QAbstractItemView.DoubleClicked
            | QAbstractItemView.EditKeyPressed
            | QAbstractItemView.AnyKeyPressed
        )
        self.scroll_table.horizontalHeader().setFixedHeight(HEADER_HEIGHT)
        self.scroll_table.horizontalHeader().setSectionResizeMode(QHeaderView.Interactive)
        self.scroll_table.setStyleSheet(
            "QTableWidget { border-top-left-radius: 0px; border-bottom-left-radius: 0px; border-left: 0px; }"
        )
        self.scroll_table.setContextMenuPolicy(Qt.CustomContextMenu)
        self.scroll_table.customContextMenuRequested.connect(self._show_context_menu)

        # Keep alias `self.table` pointing to scroll_table for compatibility
        self.table = self.scroll_table

        self.splitter.addWidget(self.frozen_table)
        self.splitter.addWidget(self.scroll_table)
        self.splitter.setStretchFactor(0, 0)
        self.splitter.setStretchFactor(1, 1)
        self.splitter.setSizes([sum(fixed_widths) + 4, 800])
        layout.addWidget(self.splitter, 1)

        # Synchronize vertical scrolling between frozen and scrollable tables
        self.scroll_table.verticalScrollBar().valueChanged.connect(self._sync_vscroll_from_right)
        self.frozen_table.verticalScrollBar().valueChanged.connect(self._sync_vscroll_from_left)
        self.frozen_table.viewport().installEventFilter(self)

        # Synchronize active row highlight when clicking either side
        self.frozen_table.currentCellChanged.connect(self._on_left_current_changed)
        self.scroll_table.currentCellChanged.connect(self._on_right_current_changed)

        # Edit handlers
        self.frozen_table.cellChanged.connect(self._on_frozen_cell_changed)
        self.scroll_table.cellChanged.connect(self._on_scroll_cell_changed)
        self.scroll_table.delete_requested.connect(self._clear_selected_cells)
        self.scroll_table.paste_requested.connect(self._paste_from_clipboard)

    def eventFilter(self, obj, event) -> bool:
        # Forward mouse wheel on frozen left columns to right vertical scrollbar
        if obj is self.frozen_table.viewport() and event.type() == QEvent.Wheel:
            QApplication.sendEvent(self.scroll_table.viewport(), event)
            return True
        return super().eventFilter(obj, event)

    def _sync_vscroll_from_right(self, val: int) -> None:
        if self._syncing_scroll:
            return
        self._syncing_scroll = True
        self.frozen_table.verticalScrollBar().setValue(val)
        self._syncing_scroll = False

    def _sync_vscroll_from_left(self, val: int) -> None:
        if self._syncing_scroll:
            return
        self._syncing_scroll = True
        self.scroll_table.verticalScrollBar().setValue(val)
        self._syncing_scroll = False

    def _on_left_current_changed(self, row: int, _col: int, _pr: int, _pc: int) -> None:
        if self._syncing_sel or row < 0:
            return
        self._syncing_sel = True
        if 0 <= row < self.scroll_table.rowCount() and self.scroll_table.columnCount() > 0:
            cur_c = max(0, self.scroll_table.currentColumn())
            self.scroll_table.setCurrentCell(row, min(cur_c, self.scroll_table.columnCount() - 1))
        self._syncing_sel = False

    def _on_right_current_changed(self, row: int, _col: int, _pr: int, _pc: int) -> None:
        if self._syncing_sel or row < 0:
            return
        self._syncing_sel = True
        if 0 <= row < self.frozen_table.rowCount():
            self.frozen_table.setCurrentCell(row, 1)
        self._syncing_sel = False

    def set_contract(self, contract: Optional[Contract]) -> None:
        self.contract = contract
        self._refresh_year_filter()
        self._render()

    def _refresh_year_filter(self) -> None:
        self.year_combo.blockSignals(True)
        prev = self.year_combo.currentData()
        self.year_combo.clear()
        self.year_combo.addItem("全部月份", "ALL")
        if self.contract:
            years = sorted({m[:4] for m in self.contract.months})
            for y in years:
                self.year_combo.addItem(f"{y} 年", y)
        idx = self.year_combo.findData(prev)
        self.year_combo.setCurrentIndex(idx if idx >= 0 else 0)
        self.year_combo.blockSignals(False)

    def _render(self) -> None:
        self._updating = True
        self.frozen_table.blockSignals(True)
        self.scroll_table.blockSignals(True)

        v_scroll = self.scroll_table.verticalScrollBar().value()
        h_scroll = self.scroll_table.horizontalScrollBar().value()

        self.frozen_table.setRowCount(0)
        self.scroll_table.clear()
        self.scroll_table.setRowCount(0)
        self._row_meta.clear()
        self._col_meta.clear()

        if not self.contract:
            self.policy_badge.setText("")
            self.match_count_lbl.setText("")
            self.frozen_table.blockSignals(False)
            self.scroll_table.blockSignals(False)
            self._updating = False
            return

        tpl_tag = "【老模板】" if (self.contract.template_type or "new") == "old" else "【新模板】"
        if self.contract.is_package:
            self.policy_badge.setText(f"{tpl_tag} 🔒 打包合同封顶模式：累计确认收入不超过 H 列折后总价(含税)")
            self.policy_badge.setProperty("class", "badge-pkg")
        else:
            self.policy_badge.setText(f"{tpl_tag} 📊 非打包合同模式：公式 = 数据 × G列含税折后单价（支持直接手填总价）")
            self.policy_badge.setProperty("class", "badge-std")
        self.policy_badge.style().unpolish(self.policy_badge)
        self.policy_badge.style().polish(self.policy_badge)

        comp = compute_contract(self.contract)
        year_filter = self.year_combo.currentData() or "ALL"
        all_slots = build_timeline_slots(self.contract.months, self.contract.subtotal_groups)

        visible_slots = []
        for s in all_slots:
            if year_filter == "ALL":
                visible_slots.append(s)
            elif s.kind == "month" and s.ym.startswith(f"{year_filter}-"):
                visible_slots.append(s)
            elif s.kind == "subtotal" and s.group:
                if any(m.startswith(f"{year_filter}-") for m in s.group.months):
                    visible_slots.append(s)

        right_headers: list[str] = []
        for slot in visible_slots:
            if slot.kind == "month":
                right_headers.append(f"{slot.ym}\n数据(可填)")
                self._col_meta.append({"kind": "data", "ym": slot.ym})
                right_headers.append(f"{slot.ym}\n确认收入")
                self._col_meta.append({"kind": "rev", "ym": slot.ym})
            elif slot.kind == "subtotal" and slot.group:
                right_headers.append(f"【分组合计】\n{slot.group.name}")
                self._col_meta.append({"kind": "subtotal", "group": slot.group})

        self.scroll_table.setColumnCount(len(right_headers))
        self.scroll_table.setHorizontalHeaderLabels(right_headers)
        for idx, cm in enumerate(self._col_meta):
            if cm["kind"] == "data":
                self.scroll_table.setColumnWidth(idx, 78)
            elif cm["kind"] == "rev":
                self.scroll_table.setColumnWidth(idx, 98)
            else:
                self.scroll_table.setColumnWidth(idx, 114)

        bold_font = QFont()
        bold_font.setBold(True)
        sec_bg = QBrush(QColor("#E2EFDA"))
        input_bg = QBrush(QColor("#FFFFFF"))
        rev_bg = QBrush(QColor("#F8FAFC"))
        mismatch_bg = QBrush(QColor("#FEE2E2"))
        mismatch_fg = QBrush(QColor("#DC2626"))
        ovr_bg = QBrush(QColor("#EEF2FF"))
        ovr_fg = QBrush(QColor("#4338CA"))
        sub_bg = QBrush(QColor("#EBF5FF"))
        cap_bg = QBrush(QColor("#FEF3C7"))
        cap_fg = QBrush(QColor("#92400E"))
        tot_bg = QBrush(QColor("#DCECD5"))
        ro_fg = QBrush(QColor("#334155"))
        flag_hint_fg = QBrush(QColor("#475569"))
        match_red_fg = QBrush(QColor("#DC2626"))
        match_row_bg = QBrush(QColor("#FEF2F2"))

        active_only = self.active_only_chk.isChecked()
        query = self.search_edit.text().strip()
        matched_item_count = 0

        for sec in self.contract.sections:
            sec_comp = comp.sections[sec.id]
            sec_items: list[LineItem] = []
            for item in sec.items:
                ci = sec_comp.items[item.id]
                has_data = any(v != 0 for v in item.monthly_data.values()) or any(
                    v != 0 for v in item.monthly_revenue_overrides.values()
                )
                has_direct_g = item.pricing_mode == "direct_tax_unit" and item.direct_tax_unit_price != 0
                if active_only and ci.discounted_tax_total == 0 and not has_data and not has_direct_g:
                    continue
                if query:
                    combined = f"{sec.title} {sec.matrix_type} {item.name} {item.topic_no}"
                    if not _fuzzy_match(query, combined):
                        continue
                sec_items.append(item)
            if (active_only or query) and not sec_items:
                continue
            matched_item_count += len(sec_items)

            # 1) Section Header + "是否提交系统" flag row
            r = self.frozen_table.rowCount()
            self.frozen_table.insertRow(r)
            self.scroll_table.insertRow(r)
            self._row_meta.append({"kind": "section_flag", "section": sec})

            for c_idx in range(FIXED_COUNT):
                txt = f"【{sec.title}】" if c_idx == 0 else ("是否提交系统 →" if c_idx == FIXED_COUNT - 1 else "")
                it = QTableWidgetItem(txt)
                it.setBackground(sec_bg)
                it.setFont(bold_font)
                if c_idx == FIXED_COUNT - 1:
                    it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                it.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
                self.frozen_table.setItem(r, c_idx, it)

            for c_idx, cm in enumerate(self._col_meta):
                if cm["kind"] == "data":
                    it = QTableWidgetItem("提交状态:")
                    it.setBackground(sec_bg)
                    it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                    it.setForeground(flag_hint_fg)
                    it.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
                    self.scroll_table.setItem(r, c_idx, it)
                elif cm["kind"] == "rev":
                    flag_txt = sec.month_flags.get(cm["ym"], "")
                    it = QTableWidgetItem(flag_txt)
                    it.setBackground(input_bg)
                    it.setTextAlignment(Qt.AlignCenter)
                    it.setToolTip("可直接输入提交状态（如：是 / 已提交），或右键整列标记")
                    self.scroll_table.setItem(r, c_idx, it)
                else:
                    it = QTableWidgetItem("")
                    it.setBackground(sec_bg)
                    it.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
                    self.scroll_table.setItem(r, c_idx, it)

            self.frozen_table.setRowHeight(r, ROW_H_SECTION)
            self.scroll_table.setRowHeight(r, ROW_H_SECTION)

            # 2) Item Rows
            for item in sec_items:
                ci = sec_comp.items[item.id]
                r = self.frozen_table.rowCount()
                self.frozen_table.insertRow(r)
                self.scroll_table.insertRow(r)
                self._row_meta.append({"kind": "item", "section": sec, "item": item})

                fixed_vals = [
                    sec.title,
                    item.name,
                    item.topic_no,
                    _fmt_money(ci.discounted_tax_unit_price),
                    _fmt_money(ci.discounted_tax_total),
                    _fmt_money(ci.total_recognized),
                    _fmt_money(ci.remaining_budget),
                ]
                for c_idx, txt in enumerate(fixed_vals):
                    cell = QTableWidgetItem(txt)
                    if c_idx == COL_TOPIC_IDX:
                        cell.setToolTip("双击可修改专题号")
                    elif c_idx == COL_G_IDX and item.pricing_mode == "direct_tax_unit":
                        cell.setText(f"{item.direct_tax_unit_price:.2f}")
                        cell.setToolTip("直接含税单价(G)：双击可直接修改，月度收入 = 数据 × G")
                    else:
                        cell.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
                    if c_idx >= 3:
                        cell.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                    if c_idx in (4, 5):
                        cell.setFont(bold_font)
                    if c_idx == COL_REM_IDX and ci.remaining_budget is not None and ci.remaining_budget <= 0 and ci.discounted_tax_total > 0:
                        cell.setForeground(cap_fg)
                    if query and c_idx in (0, 1, 2):
                        cell.setBackground(match_row_bg)
                        cell.setForeground(match_red_fg)
                        if _fuzzy_match(query, txt):
                            cell.setFont(bold_font)
                    self.frozen_table.setItem(r, c_idx, cell)

                for c_idx, cm in enumerate(self._col_meta):
                    if cm["kind"] == "data":
                        ym = cm["ym"]
                        val = item.monthly_data.get(ym, 0.0)
                        cell = QTableWidgetItem(f"{val:g}" if val != 0 else "")
                        cell.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                        cell.setBackground(input_bg)
                        cell.setToolTip(f"直接输入 {ym} 发生数据，系统自动按公式计算确认收入")
                        self.scroll_table.setItem(r, c_idx, cell)
                    elif cm["kind"] == "rev":
                        ym = cm["ym"]
                        rev = ci.monthly_revenue.get(ym, 0.0)
                        capped = ci.monthly_capped.get(ym, False)
                        overridden = ci.monthly_overridden.get(ym, False)
                        mismatch = ci.monthly_formula_mismatch.get(ym, False)
                        formula_rev = ci.monthly_formula_revenue.get(ym, 0.0)
                        cell = QTableWidgetItem(_fmt_money(rev) if rev != 0 or capped or overridden else "0.00")
                        cell.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                        if mismatch:
                            cell.setBackground(mismatch_bg)
                            cell.setForeground(mismatch_fg)
                            cell.setFont(bold_font)
                            cell.setToolTip(
                                f"⚠ 该格数值（¥{_fmt_money(rev)}）与公式试算（¥{_fmt_money(formula_rev)}）不一致，可能存在计算问题；"
                                "已保留表格/手填原值，不影响正常操作（清空或右键可恢复公式计算）"
                            )
                        elif overridden:
                            cell.setBackground(ovr_bg)
                            cell.setForeground(ovr_fg)
                            cell.setFont(bold_font)
                            cell.setToolTip("直接手填总价（与公式一致）；清空该格或右键可恢复公式模式")
                        elif capped:
                            cell.setBackground(cap_bg)
                            cell.setForeground(cap_fg)
                            cell.setFont(bold_font)
                            cell.setToolTip("打包合同已触发 H 列折后总价(含税) 封顶；双击可直接手填总价覆盖")
                        else:
                            cell.setBackground(rev_bg)
                            cell.setForeground(ro_fg)
                            cell.setToolTip("按公式自动计算；也可双击直接手填总价（清空后恢复公式）")
                        self.scroll_table.setItem(r, c_idx, cell)
                    else:
                        grp = cm["group"]
                        sval = ci.subtotal_values.get(grp.id, 0.0)
                        cell = QTableWidgetItem(_fmt_money(sval))
                        cell.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                        cell.setBackground(sub_bg)
                        cell.setFont(bold_font)
                        cell.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
                        self.scroll_table.setItem(r, c_idx, cell)

                self.frozen_table.setRowHeight(r, ROW_H_ITEM)
                self.scroll_table.setRowHeight(r, ROW_H_ITEM)

        # Update match count badge
        if not query:
            self.match_count_lbl.setText("")
        elif matched_item_count > 0:
            self.match_count_lbl.setStyleSheet("font-weight: 600; color: #DC2626;")
            self.match_count_lbl.setText(f"命中 {matched_item_count} 行")
        else:
            self.match_count_lbl.setStyleSheet("font-weight: 600; color: #64748B;")
            hint_extra = "（可取消勾选「仅显示有效项」搜全表）" if active_only else ""
            self.match_count_lbl.setText(f"无匹配{hint_extra}")

        # 3) Grand total / filtered subtotal footer row
        r = self.frozen_table.rowCount()
        self.frozen_table.insertRow(r)
        self.scroll_table.insertRow(r)
        self._row_meta.append({"kind": "total"})

        if query:
            vis_h, vis_rec, vis_rem, vis_m_tot, vis_s_tot = self._sum_visible_items(comp)
            tot_label = "命中行汇总"
        else:
            vis_h = comp.discounted_h_total
            vis_rec = comp.total_recognized
            vis_rem = comp.remaining_total
            vis_m_tot = comp.monthly_totals
            vis_s_tot = comp.subtotal_totals
            tot_label = "合同月度汇总"

        tot_fixed = [
            tot_label,
            "",
            "",
            "",
            _fmt_money(vis_h),
            _fmt_money(vis_rec),
            _fmt_money(vis_rem),
        ]
        for c_idx, txt in enumerate(tot_fixed):
            cell = QTableWidgetItem(txt)
            cell.setBackground(tot_bg)
            cell.setFont(bold_font)
            if c_idx >= 4:
                cell.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
            cell.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
            self.frozen_table.setItem(r, c_idx, cell)

        for c_idx, cm in enumerate(self._col_meta):
            if cm["kind"] == "data":
                txt = ""
            elif cm["kind"] == "rev":
                txt = _fmt_money(vis_m_tot.get(cm["ym"], 0.0))
            else:
                txt = _fmt_money(vis_s_tot.get(cm["group"].id, 0.0))
            cell = QTableWidgetItem(txt)
            cell.setBackground(tot_bg)
            cell.setFont(bold_font)
            cell.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
            cell.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
            self.scroll_table.setItem(r, c_idx, cell)

        self.frozen_table.setRowHeight(r, ROW_H_TOTAL)
        self.scroll_table.setRowHeight(r, ROW_H_TOTAL)

        self.scroll_table.verticalScrollBar().setValue(v_scroll)
        self.frozen_table.verticalScrollBar().setValue(v_scroll)
        self.scroll_table.horizontalScrollBar().setValue(h_scroll)
        self.frozen_table.blockSignals(False)
        self.scroll_table.blockSignals(False)
        self._updating = False

    def _sum_visible_items(self, comp) -> tuple[float, float, Optional[float], dict[str, float], dict[int, float]]:
        vis_h = 0.0
        vis_rec = 0.0
        is_pkg = bool(self.contract and self.contract.is_package)
        vis_rem: Optional[float] = 0.0 if is_pkg else None
        m_tot: dict[str, float] = {}
        s_tot: dict[int, float] = {}
        for meta in self._row_meta:
            if meta["kind"] != "item":
                continue
            ci = comp.sections[meta["section"].id].items[meta["item"].id]
            vis_h += ci.discounted_tax_total
            vis_rec += ci.total_recognized
            if vis_rem is not None and ci.remaining_budget is not None:
                vis_rem += ci.remaining_budget
            for ym, v in ci.monthly_revenue.items():
                m_tot[ym] = round(m_tot.get(ym, 0.0) + v, 2)
            for gid, v in ci.subtotal_values.items():
                s_tot[gid] = round(s_tot.get(gid, 0.0) + v, 2)
        return (
            round(vis_h, 2),
            round(vis_rec, 2),
            round(vis_rem, 2) if vis_rem is not None else None,
            m_tot,
            s_tot,
        )

    def _refresh_computed_in_place(self) -> None:
        """Recalculate and refresh all computed cells WITHOUT destroying focus or scroll position."""
        if not self.contract:
            return
        self._updating = True
        self.frozen_table.blockSignals(True)
        self.scroll_table.blockSignals(True)

        comp = compute_contract(self.contract)
        bold_font = QFont()
        bold_font.setBold(True)
        normal_font = QFont()
        rev_bg = QBrush(QColor("#F8FAFC"))
        mismatch_bg = QBrush(QColor("#FEE2E2"))
        mismatch_fg = QBrush(QColor("#DC2626"))
        ovr_bg = QBrush(QColor("#EEF2FF"))
        ovr_fg = QBrush(QColor("#4338CA"))
        cap_bg = QBrush(QColor("#FEF3C7"))
        cap_fg = QBrush(QColor("#92400E"))
        ro_fg = QBrush(QColor("#334155"))
        default_fg = QBrush(QColor("#111827"))

        for r, meta in enumerate(self._row_meta):
            if meta["kind"] == "item":
                sec: Section = meta["section"]
                item: LineItem = meta["item"]
                ci = comp.sections[sec.id].items[item.id]

                rec_cell = self.frozen_table.item(r, COL_REC_IDX)
                if rec_cell:
                    rec_cell.setText(_fmt_money(ci.total_recognized))
                rem_cell = self.frozen_table.item(r, COL_REM_IDX)
                if rem_cell:
                    rem_cell.setText(_fmt_money(ci.remaining_budget))
                    rem_cell.setForeground(
                        cap_fg
                        if (ci.remaining_budget is not None and ci.remaining_budget <= 0 and ci.discounted_tax_total > 0)
                        else default_fg
                    )

                for c_idx, cm in enumerate(self._col_meta):
                    if cm["kind"] == "rev":
                        ym = cm["ym"]
                        rev = ci.monthly_revenue.get(ym, 0.0)
                        capped = ci.monthly_capped.get(ym, False)
                        overridden = ci.monthly_overridden.get(ym, False)
                        mismatch = ci.monthly_formula_mismatch.get(ym, False)
                        formula_rev = ci.monthly_formula_revenue.get(ym, 0.0)
                        cell = self.scroll_table.item(r, c_idx)
                        if cell:
                            cell.setText(_fmt_money(rev) if rev != 0 or capped or overridden else "0.00")
                            if mismatch:
                                cell.setBackground(mismatch_bg)
                                cell.setForeground(mismatch_fg)
                                cell.setFont(bold_font)
                                cell.setToolTip(
                                    f"⚠ 该格数值（¥{_fmt_money(rev)}）与公式试算（¥{_fmt_money(formula_rev)}）不一致，可能存在计算问题；"
                                    "已保留表格/手填原值，不影响正常操作（清空或右键可恢复公式计算）"
                                )
                            elif overridden:
                                cell.setBackground(ovr_bg)
                                cell.setForeground(ovr_fg)
                                cell.setFont(bold_font)
                                cell.setToolTip("直接手填总价（与公式一致）；清空该格或右键可恢复公式模式")
                            elif capped:
                                cell.setBackground(cap_bg)
                                cell.setForeground(cap_fg)
                                cell.setFont(bold_font)
                                cell.setToolTip("打包合同已触发 H 列折后总价(含税) 封顶；双击可直接手填总价覆盖")
                            else:
                                cell.setBackground(rev_bg)
                                cell.setForeground(ro_fg)
                                cell.setFont(normal_font)
                                cell.setToolTip("按公式自动计算；也可双击直接手填总价（清空后恢复公式）")
                    elif cm["kind"] == "subtotal":
                        grp = cm["group"]
                        cell = self.scroll_table.item(r, c_idx)
                        if cell:
                            cell.setText(_fmt_money(ci.subtotal_values.get(grp.id, 0.0)))

            elif meta["kind"] == "total":
                if self.search_edit.text().strip():
                    vis_h, vis_rec, vis_rem, vis_m_tot, vis_s_tot = self._sum_visible_items(comp)
                else:
                    vis_h = comp.discounted_h_total
                    vis_rec = comp.total_recognized
                    vis_rem = comp.remaining_total
                    vis_m_tot = comp.monthly_totals
                    vis_s_tot = comp.subtotal_totals

                for col_i, val in (
                    (4, vis_h),
                    (COL_REC_IDX, vis_rec),
                    (COL_REM_IDX, vis_rem),
                ):
                    cell = self.frozen_table.item(r, col_i)
                    if cell:
                        cell.setText(_fmt_money(val))

                for c_idx, cm in enumerate(self._col_meta):
                    cell = self.scroll_table.item(r, c_idx)
                    if not cell:
                        continue
                    if cm["kind"] == "rev":
                        cell.setText(_fmt_money(vis_m_tot.get(cm["ym"], 0.0)))
                    elif cm["kind"] == "subtotal":
                        cell.setText(_fmt_money(vis_s_tot.get(cm["group"].id, 0.0)))

        self.frozen_table.blockSignals(False)
        self.scroll_table.blockSignals(False)
        self._updating = False

    def _on_frozen_cell_changed(self, row: int, col: int) -> None:
        if self._updating or not self.contract or col not in (COL_TOPIC_IDX, COL_G_IDX) or row >= len(self._row_meta):
            return
        meta = self._row_meta[row]
        if meta["kind"] != "item":
            return
        item: LineItem = meta["item"]
        txt = (self.frozen_table.item(row, col).text() or "").strip()

        if col == COL_TOPIC_IDX:
            if txt == item.topic_no:
                return
            if self._record_undo:
                self._record_undo(self.contract.id, f"修改「{item.name}」专题号")
            item.topic_no = txt
            self.db.update_line_item(item)
            self.values_updated.emit()
        elif col == COL_G_IDX and item.pricing_mode == "direct_tax_unit":
            try:
                new_g = max(0.0, float(txt.replace(",", "") or 0))
            except ValueError:
                QMessageBox.warning(self, "输入无效", "含税单价(G)必须为有效数字。")
                self._updating = True
                self.frozen_table.blockSignals(True)
                self.frozen_table.item(row, col).setText(f"{item.direct_tax_unit_price:.2f}")
                self.frozen_table.blockSignals(False)
                self._updating = False
                return
            if new_g == item.direct_tax_unit_price:
                return
            if self._record_undo:
                self._record_undo(self.contract.id, f"修改「{item.name}」折后含税单价(G)")
            item.direct_tax_unit_price = new_g
            self.db.update_line_item(item)
            self._updating = True
            self.frozen_table.blockSignals(True)
            self.frozen_table.item(row, col).setText(f"{new_g:.2f}")
            self.frozen_table.blockSignals(False)
            self._updating = False
            self._refresh_computed_in_place()
            self.values_updated.emit()

    def _on_scroll_cell_changed(self, row: int, col: int) -> None:
        if self._updating or not self.contract or row >= len(self._row_meta) or col >= len(self._col_meta):
            return
        meta = self._row_meta[row]
        cm = self._col_meta[col]
        txt = (self.scroll_table.item(row, col).text() or "").strip()

        if meta["kind"] == "section_flag" and cm["kind"] == "rev":
            sec: Section = meta["section"]
            ym = cm["ym"]
            old_txt = sec.month_flags.get(ym, "")
            if txt == old_txt:
                return
            if self._record_undo:
                self._record_undo(self.contract.id, f"修改「{sec.title}」{ym}提交状态")
            if txt:
                sec.month_flags[ym] = txt
            else:
                sec.month_flags.pop(ym, None)
            self.db.set_section_month_flag(sec.id, ym, txt)
            return

        if meta["kind"] == "item" and cm["kind"] == "data":
            item: LineItem = meta["item"]
            ym = cm["ym"]
            try:
                val = float(txt.replace(",", "")) if txt else 0.0
            except ValueError:
                QMessageBox.warning(self, "输入无效", "月度数据必须为有效数字（支持负数冲红）。")
                self._updating = True
                self.scroll_table.blockSignals(True)
                old_v = item.monthly_data.get(ym, 0.0)
                self.scroll_table.item(row, col).setText(f"{old_v:g}" if old_v != 0 else "")
                self.scroll_table.blockSignals(False)
                self._updating = False
                return

            old_val = item.monthly_data.get(ym, 0.0)
            had_override = ym in item.monthly_revenue_overrides
            if val == old_val and not had_override:
                return
            if self._record_undo:
                self._record_undo(self.contract.id, f"修改「{item.name}」{ym}月度数据")
            if val == 0:
                item.monthly_data.pop(ym, None)
            else:
                item.monthly_data[ym] = val
            # Editing data switches this month cell back to formula mode
            item.monthly_revenue_overrides.pop(ym, None)
            self.db.set_monthly_entry(item.id, ym, val, revenue_override=None)

            # Format cell cleanly & refresh all computed cells in-place without losing focus!
            self._updating = True
            self.scroll_table.blockSignals(True)
            self.scroll_table.item(row, col).setText(f"{val:g}" if val != 0 else "")
            self.scroll_table.blockSignals(False)
            self._updating = False

            self._refresh_computed_in_place()
            self.values_updated.emit()
            return

        if meta["kind"] == "item" and cm["kind"] == "rev":
            item = meta["item"]
            ym = cm["ym"]
            if not txt:
                # Empty clears direct total override and restores formula mode
                if ym not in item.monthly_revenue_overrides:
                    self._refresh_computed_in_place()
                    return
                if self._record_undo:
                    self._record_undo(self.contract.id, f"恢复「{item.name}」{ym}公式计算")
                item.monthly_revenue_overrides.pop(ym, None)
                self.db.set_monthly_revenue_override(item.id, ym, None)
                self._refresh_computed_in_place()
                self.values_updated.emit()
                return

            try:
                new_rev = round(float(txt.replace(",", "")), 2)
            except ValueError:
                QMessageBox.warning(self, "输入无效", "确认收入总价必须为有效数字（支持负数冲红，清空则恢复公式）。")
                self._refresh_computed_in_place()
                return

            if ym in item.monthly_revenue_overrides and abs(item.monthly_revenue_overrides[ym] - new_rev) < 1e-6:
                self._refresh_computed_in_place()
                return
            if self._record_undo:
                self._record_undo(self.contract.id, f"直接填写「{item.name}」{ym}确认收入总价")
            item.monthly_revenue_overrides[ym] = new_rev
            self.db.set_monthly_revenue_override(item.id, ym, new_rev)
            self._refresh_computed_in_place()
            self.values_updated.emit()

    def _clear_selected_cells(self) -> None:
        if not self.contract:
            return
        selected = self.scroll_table.selectedIndexes()
        if not selected:
            return
        targets = []
        for idx in selected:
            r, c = idx.row(), idx.column()
            if r >= len(self._row_meta) or c >= len(self._col_meta):
                continue
            meta = self._row_meta[r]
            cm = self._col_meta[c]
            if (meta["kind"] == "item" and cm["kind"] in ("data", "rev")) or (
                meta["kind"] == "section_flag" and cm["kind"] == "rev"
            ):
                targets.append((r, c, meta, cm))
        if not targets:
            return
        if self._record_undo:
            self._record_undo(self.contract.id, f"清空 {len(targets)} 个月度单元格")
        self._updating = True
        self.scroll_table.blockSignals(True)
        for r, c, meta, cm in targets:
            if meta["kind"] == "item" and cm["kind"] == "data":
                item: LineItem = meta["item"]
                ym = cm["ym"]
                item.monthly_data.pop(ym, None)
                self.db.set_monthly_entry(item.id, ym, 0.0, preserve_override=True)
                self.scroll_table.item(r, c).setText("")
            elif meta["kind"] == "item" and cm["kind"] == "rev":
                item = meta["item"]
                ym = cm["ym"]
                if ym in item.monthly_revenue_overrides:
                    item.monthly_revenue_overrides.pop(ym, None)
                    self.db.set_monthly_revenue_override(item.id, ym, None)
            else:
                sec: Section = meta["section"]
                ym = cm["ym"]
                sec.month_flags.pop(ym, None)
                self.db.set_section_month_flag(sec.id, ym, "")
                self.scroll_table.item(r, c).setText("")
        self.scroll_table.blockSignals(False)
        self._updating = False
        self._refresh_computed_in_place()
        self.values_updated.emit()

    def _paste_from_clipboard(self) -> None:
        """Paste single or multi-row numbers from clipboard into editable monthly Data column."""
        if not self.contract:
            return
        start_r = self.scroll_table.currentRow()
        start_c = self.scroll_table.currentColumn()
        if start_r < 0 or start_c < 0 or start_c >= len(self._col_meta):
            return
        if self._col_meta[start_c]["kind"] != "data":
            return
        text = QApplication.clipboard().text()
        if not text:
            return
        lines = [ln.strip() for ln in text.splitlines() if ln.strip() != ""]
        if not lines:
            return

        updates: list[tuple[int, LineItem, str, float]] = []
        r = start_r
        for ln in lines:
            first_cell = ln.split("\t")[0].strip().replace(",", "")
            try:
                val = float(first_cell)
            except ValueError:
                continue
            while r < len(self._row_meta) and self._row_meta[r]["kind"] != "item":
                r += 1
            if r >= len(self._row_meta):
                break
            updates.append((r, self._row_meta[r]["item"], self._col_meta[start_c]["ym"], val))
            r += 1

        if not updates:
            return
        if self._record_undo:
            self._record_undo(self.contract.id, f"粘贴 {len(updates)} 条月度数据")
        self._updating = True
        self.scroll_table.blockSignals(True)
        for row_i, item, ym, val in updates:
            if val == 0:
                item.monthly_data.pop(ym, None)
            else:
                item.monthly_data[ym] = val
            self.db.set_monthly_entry(item.id, ym, val)
            self.scroll_table.item(row_i, start_c).setText(f"{val:g}" if val != 0 else "")
        self.scroll_table.blockSignals(False)
        self._updating = False
        self._refresh_computed_in_place()
        self.values_updated.emit()

    def _show_context_menu(self, pos) -> None:
        if not self.contract:
            return
        row = self.scroll_table.rowAt(pos.y())
        col = self.scroll_table.columnAt(pos.x())
        if row < 0 or col < 0 or row >= len(self._row_meta) or col >= len(self._col_meta):
            return
        meta = self._row_meta[row]
        cm = self._col_meta[col]
        menu = QMenu(self)

        if meta["kind"] == "section_flag" and cm["kind"] == "rev":
            ym = cm["ym"]
            sec: Section = meta["section"]
            act_yes = menu.addAction(f"本模块 {ym} 标记为「是」")
            act_sub = menu.addAction(f"本模块 {ym} 标记为「已提交」")
            act_clr = menu.addAction(f"清空本模块 {ym} 提交状态")
            menu.addSeparator()
            act_all_yes = menu.addAction(f"本合同所有模块 {ym} 全部标记为「是」")
            act_all_clr = menu.addAction(f"本合同所有模块 {ym} 全部清空")

            chosen = menu.exec(self.scroll_table.viewport().mapToGlobal(pos))
            if chosen in (act_yes, act_sub, act_clr):
                val = "是" if chosen == act_yes else ("已提交" if chosen == act_sub else "")
                if self._record_undo:
                    self._record_undo(self.contract.id, f"设置「{sec.title}」{ym}提交状态")
                if val:
                    sec.month_flags[ym] = val
                else:
                    sec.month_flags.pop(ym, None)
                self.db.set_section_month_flag(sec.id, ym, val)
                self._updating = True
                self.scroll_table.blockSignals(True)
                self.scroll_table.item(row, col).setText(val)
                self.scroll_table.blockSignals(False)
                self._updating = False
            elif chosen in (act_all_yes, act_all_clr):
                val = "是" if chosen == act_all_yes else ""
                if self._record_undo:
                    self._record_undo(self.contract.id, f"批量设置 {ym} 提交状态")
                self._updating = True
                self.scroll_table.blockSignals(True)
                for r_i, rm in enumerate(self._row_meta):
                    if rm["kind"] == "section_flag":
                        s_obj: Section = rm["section"]
                        if val:
                            s_obj.month_flags[ym] = val
                        else:
                            s_obj.month_flags.pop(ym, None)
                        self.db.set_section_month_flag(s_obj.id, ym, val)
                        self.scroll_table.item(r_i, col).setText(val)
                self.scroll_table.blockSignals(False)
                self._updating = False

        elif meta["kind"] == "item" and cm["kind"] == "data":
            act_clr = menu.addAction("清空选中数据 (Delete)")
            act_paste = menu.addAction("从剪贴板粘贴数据 (Ctrl+V)")
            chosen = menu.exec(self.scroll_table.viewport().mapToGlobal(pos))
            if chosen == act_clr:
                self._clear_selected_cells()
            elif chosen == act_paste:
                self._paste_from_clipboard()

        elif meta["kind"] == "item" and cm["kind"] == "rev":
            item = meta["item"]
            ym = cm["ym"]
            is_ovr = ym in item.monthly_revenue_overrides
            act_restore = menu.addAction("恢复按公式计算（清除手填总价）")
            act_restore.setEnabled(is_ovr)
            chosen = menu.exec(self.scroll_table.viewport().mapToGlobal(pos))
            if chosen == act_restore and is_ovr:
                if self._record_undo:
                    self._record_undo(self.contract.id, f"恢复「{item.name}」{ym}公式计算")
                item.monthly_revenue_overrides.pop(ym, None)
                self.db.set_monthly_revenue_override(item.id, ym, None)
                self._refresh_computed_in_place()
                self.values_updated.emit()

    def _quick_add_months(self) -> None:
        if not self.contract:
            return
        dlg = QuickAddMonthsDialog(self.contract.months, self)
        if not dlg.exec():
            return
        added = dlg.new_months()
        if not added:
            return

        targets = (
            [self.db.get_contract(c.id) for c in self.db.list_contracts(self.contract.workbook_id)]
            if dlg.sync_workbook_chk.isChecked()
            else [self.contract]
        )
        added_years = sorted({m[:4] for m in added})

        for c in targets:
            if c is None:
                continue
            if self._record_undo:
                self._record_undo(
                    c.id,
                    f"添加月份 ({added[0]}~{added[-1]})" if len(added) > 1 else f"添加月份 ({added[0]})",
                )
            merged_months = sorted(set(c.months) | set(added))
            groups = [
                SubtotalGroup(
                    id=g.id,
                    contract_id=c.id,
                    name=g.name,
                    after_ym=g.after_ym,
                    months=list(g.months),
                    sort_order=g.sort_order,
                )
                for g in c.subtotal_groups
            ]
            if dlg.auto_year_subtotal_chk.isChecked():
                for yr in added_years:
                    yr_months = [m for m in merged_months if m.startswith(f"{yr}-")]
                    yr_title = f"{yr}年收入 合计"
                    existing_grp = next((g for g in groups if yr in g.name and "年" in g.name), None)
                    if existing_grp is not None:
                        existing_grp.months = yr_months
                        existing_grp.after_ym = yr_months[-1]
                    else:
                        groups.append(
                            SubtotalGroup(
                                id=0,
                                contract_id=c.id,
                                name=yr_title,
                                after_ym=yr_months[-1],
                                months=yr_months,
                                sort_order=len(groups),
                            )
                        )
            self.db.update_contract_timeline(c.id, merged_months, groups)

        cur_yr = self.year_combo.currentData()
        if cur_yr not in (None, "ALL") and cur_yr not in added_years:
            self.year_combo.setCurrentIndex(0)
        self.data_changed.emit()
        self.scroll_table.horizontalScrollBar().setValue(self.scroll_table.horizontalScrollBar().maximum())

    def _open_timeline_config(self) -> None:
        if not self.contract:
            return
        dlg = TimelineSubtotalDialog(
            self.contract.months, self.contract.subtotal_groups, self
        )
        if dlg.exec():
            if dlg.apply_all_chk.isChecked():
                for c in self.db.list_contracts(self.contract.workbook_id):
                    if self._record_undo:
                        self._record_undo(c.id, "配置月份与分组合计列")
                    self.db.update_contract_timeline(c.id, dlg.months, dlg.groups)
            else:
                if self._record_undo:
                    self._record_undo(self.contract.id, "配置月份与分组合计列")
                self.db.update_contract_timeline(self.contract.id, dlg.months, dlg.groups)
            self.data_changed.emit()
