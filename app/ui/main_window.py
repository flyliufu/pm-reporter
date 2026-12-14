"""Main Window: multi-workbook/multi-sheet navigation, contract header editor, KPI cards, and tabs."""
from __future__ import annotations

from pathlib import Path
from typing import Optional

from PySide6.QtCore import Qt
from PySide6.QtGui import QAction, QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QComboBox,
    QDoubleSpinBox,
    QFileDialog,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMenu,
    QMessageBox,
    QProgressDialog,
    QPushButton,
    QSplitter,
    QTabWidget,
    QToolBar,
    QTreeWidget,
    QTreeWidgetItem,
    QVBoxLayout,
    QWidget,
)

from app.calculator import compute_contract
from app.database import Database
from app.excel_io import export_contracts_to_excel, import_excel_workbook
from app.models import CONTRACT_STATUSES, Contract, TEMPLATE_TYPE_LABELS, normalize_client_name
from app.paths import app_base_dir, default_db_path, template_xlsx_path
from app.ui.dialogs import ExportExcelDialog, ImportExcelDialog
from app.ui.pricing_tab import PricingTab
from app.ui.revenue_tab import RevenueTab
from app.ui.summary_tab import SummaryTab
from app.undo import DEFAULT_MAX_UNDO_STEPS, UndoManager
from app.workers import ExcelExportWorker, ExcelImportWorker


def _make_kpi_card(title: str) -> tuple[QFrame, QLabel]:
    card = QFrame()
    card.setProperty("class", "card")
    lay = QVBoxLayout(card)
    lay.setContentsMargins(12, 8, 12, 8)
    lay.setSpacing(2)
    t = QLabel(title)
    t.setProperty("class", "kpi-title")
    v = QLabel("-")
    v.setProperty("class", "kpi-value")
    lay.addWidget(t)
    lay.addWidget(v)
    return card, v


class MainWindow(QMainWindow):
    def __init__(self, db_path: Optional[Path] = None):
        super().__init__()
        self.db = Database(db_path or default_db_path())
        self.undo_mgr = UndoManager(max_steps=DEFAULT_MAX_UNDO_STEPS)
        self.current_contract: Optional[Contract] = None
        self._header_loading = False
        self._import_worker: Optional[ExcelImportWorker] = None
        self._import_progress: Optional[QProgressDialog] = None
        self._export_worker: Optional[ExcelExportWorker] = None
        self._export_progress: Optional[QProgressDialog] = None
        self._last_export_dir: Path = app_base_dir()
        self._saved_sidebar_width: int = 280
        self._pricing_dirty: bool = False

        self.setWindowTitle("生物样本检测合同报价与月度收入确认管理工具 (SQLite · 多Sheet)")
        self.resize(1460, 880)

        self._build_toolbar()
        self._build_shortcuts()
        self._build_body()
        self._seed_demo_if_empty()
        self._reload_tree()
        self.summary_tab.reload_filters()
        self.statusBar().showMessage(
            f"数据库已连接: {self.db.db_path}  |  支持 Ctrl+Z 撤销 / Ctrl+Y 重做（每份合同最多保留 {self.undo_mgr.max_steps} 步）"
        )

    def closeEvent(self, event) -> None:
        if self._import_worker is not None and self._import_worker.isRunning():
            self._import_worker.requestInterruption()
            self._import_worker.wait(5000)
        if self._export_worker is not None and self._export_worker.isRunning():
            self._export_worker.requestInterruption()
            self._export_worker.wait(5000)
        self.db.close()
        super().closeEvent(event)

    def _build_toolbar(self) -> None:
        tb = QToolBar("主工具栏")
        tb.setMovable(False)
        self.addToolBar(tb)

        self.btn_toggle_sidebar = QPushButton("◀ 收起左侧栏")
        self.btn_toggle_sidebar.setToolTip("一键收起/展开左侧合同导航树 (Ctrl+B)")
        self.btn_toggle_header = QPushButton("▲ 收起抬头")
        self.btn_toggle_header.setToolTip("收起/展开顶部合同抬头信息区，增大表格显示面积")
        btn_import = QPushButton("📥 导入 Excel (多Sheet)")
        btn_export = QPushButton("📤 导出原样式 Excel")
        btn_export.setProperty("class", "primary")
        btn_new_wb = QPushButton("+ 新建工作簿")
        btn_new_contract = QPushButton("+ 新建合同(Sheet)")
        btn_backup = QPushButton("💾 备份数据库")
        btn_restore = QPushButton("♻ 恢复数据库")
        self.btn_undo = QPushButton("↩ 撤销 (Ctrl+Z)")
        self.btn_redo = QPushButton("↪ 重做 (Ctrl+Y)")
        self.btn_undo.setEnabled(False)
        self.btn_redo.setEnabled(False)

        self.btn_toggle_sidebar.clicked.connect(lambda: self._toggle_sidebar())
        self.btn_toggle_header.clicked.connect(lambda: self._toggle_header())
        btn_import.clicked.connect(lambda: self._import_excel())
        btn_export.clicked.connect(lambda: self._export_excel())
        btn_new_wb.clicked.connect(lambda: self._create_workbook())
        btn_new_contract.clicked.connect(lambda: self._create_contract())
        btn_backup.clicked.connect(lambda: self._backup_db())
        btn_restore.clicked.connect(lambda: self._restore_db())
        self.btn_undo.clicked.connect(lambda: self._undo())
        self.btn_redo.clicked.connect(lambda: self._redo())

        for w in (self.btn_toggle_sidebar, self.btn_toggle_header):
            tb.addWidget(w)
        tb.addSeparator()
        for w in (btn_import, btn_export):
            tb.addWidget(w)
        tb.addSeparator()
        for w in (btn_new_wb, btn_new_contract):
            tb.addWidget(w)
        tb.addSeparator()
        for w in (self.btn_undo, self.btn_redo):
            tb.addWidget(w)
        tb.addSeparator()
        for w in (btn_backup, btn_restore):
            tb.addWidget(w)

    def _build_shortcuts(self) -> None:
        self._sc_undo = QShortcut(QKeySequence("Ctrl+Z"), self)
        self._sc_undo.setContext(Qt.WindowShortcut)
        self._sc_undo.activated.connect(self._undo)

        self._sc_redo = QShortcut(QKeySequence("Ctrl+Y"), self)
        self._sc_redo.setContext(Qt.WindowShortcut)
        self._sc_redo.activated.connect(self._redo)

        self._sc_redo_alt = QShortcut(QKeySequence("Ctrl+Shift+Z"), self)
        self._sc_redo_alt.setContext(Qt.WindowShortcut)
        self._sc_redo_alt.activated.connect(self._redo)

        self._sc_sidebar = QShortcut(QKeySequence("Ctrl+B"), self)
        self._sc_sidebar.setContext(Qt.WindowShortcut)
        self._sc_sidebar.activated.connect(self._toggle_sidebar)

    def _build_body(self) -> None:
        self.main_splitter = QSplitter(Qt.Horizontal)
        self.setCentralWidget(self.main_splitter)

        # ---- Left Sidebar ----
        self.left_widget = QWidget()
        left_lay = QVBoxLayout(self.left_widget)
        left_lay.setContentsMargins(8, 8, 4, 8)
        left_lay.setSpacing(6)

        search_row = QHBoxLayout()
        search_row.setSpacing(4)
        self.search_edit = QLineEdit()
        self.search_edit.setPlaceholderText("搜索 客户 / 合同号 / PM / Sheet...")
        self.search_edit.setClearButtonEnabled(True)
        self.search_edit.textChanged.connect(self._reload_tree)
        mini_collapse_btn = QPushButton("◀")
        mini_collapse_btn.setFixedWidth(28)
        mini_collapse_btn.setToolTip("收起左侧栏 (Ctrl+B)")
        mini_collapse_btn.clicked.connect(lambda: self._toggle_sidebar())
        search_row.addWidget(self.search_edit, 1)
        search_row.addWidget(mini_collapse_btn)
        left_lay.addLayout(search_row)

        self.tree = QTreeWidget()
        self.tree.setHeaderHidden(True)
        self.tree.itemSelectionChanged.connect(self._on_tree_selected)
        self.tree.setContextMenuPolicy(Qt.CustomContextMenu)
        self.tree.customContextMenuRequested.connect(self._show_tree_menu)
        left_lay.addWidget(self.tree, 1)

        left_hint = QLabel("右键工作簿或合同可复制、导出或删除")
        left_hint.setStyleSheet("color: #64748B; font-size: 11px;")
        left_lay.addWidget(left_hint)
        self.main_splitter.addWidget(self.left_widget)

        # ---- Right Main Area ----
        right_widget = QWidget()
        right_lay = QVBoxLayout(right_widget)
        right_lay.setContentsMargins(6, 8, 10, 8)
        right_lay.setSpacing(8)

        # Header editor card
        self.hdr_card = QFrame()
        self.hdr_card.setProperty("class", "card")
        grid = QGridLayout(self.hdr_card)
        grid.setContentsMargins(12, 10, 12, 10)
        grid.setHorizontalSpacing(10)
        grid.setVerticalSpacing(6)

        self.ed_sheet = QLineEdit()
        self.ed_client = QLineEdit()
        self.ed_contract_no = QLineEdit()
        self.ed_pm = QLineEdit()
        self.ed_project = QLineEdit()
        self.cb_package = QComboBox()
        self.cb_package.addItem("否（非打包 · 据实确认）", False)
        self.cb_package.addItem("是（打包 · 按H列封顶）", True)

        self.cb_status = QComboBox()
        for st in CONTRACT_STATUSES:
            self.cb_status.addItem(st, st)

        self.cb_template = QComboBox()
        for k, v in TEMPLATE_TYPE_LABELS.items():
            self.cb_template.addItem(v, k)

        self.sp_discount_price = QDoubleSpinBox()
        self.sp_discount_price.setRange(0, 1e11)
        self.sp_discount_price.setDecimals(2)
        self.sp_discount_price.setPrefix("¥ ")

        self.sp_tax_rate = QDoubleSpinBox()
        self.sp_tax_rate.setRange(0, 100)
        self.sp_tax_rate.setDecimals(2)
        self.sp_tax_rate.setSuffix(" %")
        self.sp_tax_rate.setValue(6.0)

        save_hdr_btn = QPushButton("应用抬头修改")
        save_hdr_btn.setProperty("class", "primary")
        save_hdr_btn.clicked.connect(self._save_header)

        for ed in (self.ed_sheet, self.ed_client, self.ed_contract_no, self.ed_pm, self.ed_project):
            ed.editingFinished.connect(self._save_header)
        self.cb_package.currentIndexChanged.connect(self._save_header)
        self.cb_status.currentIndexChanged.connect(self._save_header)
        self.cb_template.currentIndexChanged.connect(self._save_header)
        self.sp_discount_price.editingFinished.connect(self._save_header)
        self.sp_tax_rate.editingFinished.connect(self._save_header)

        grid.addWidget(QLabel("Sheet名:"), 0, 0)
        grid.addWidget(self.ed_sheet, 0, 1)
        grid.addWidget(QLabel("客户名称:"), 0, 2)
        grid.addWidget(self.ed_client, 0, 3, 1, 2)
        grid.addWidget(QLabel("合同号:"), 0, 5)
        grid.addWidget(self.ed_contract_no, 0, 6)
        grid.addWidget(QLabel("打包合同:"), 0, 7)
        grid.addWidget(self.cb_package, 0, 8)
        grid.addWidget(QLabel("合同状态:"), 0, 9)
        grid.addWidget(self.cb_status, 0, 10)

        grid.addWidget(QLabel("PM:"), 1, 0)
        grid.addWidget(self.ed_pm, 1, 1)
        grid.addWidget(QLabel("项目名称:"), 1, 2)
        grid.addWidget(self.ed_project, 1, 3, 1, 2)
        grid.addWidget(QLabel("优惠后总价:"), 1, 5)
        grid.addWidget(self.sp_discount_price, 1, 6)
        grid.addWidget(QLabel("税率:"), 1, 7)
        grid.addWidget(self.sp_tax_rate, 1, 8)
        grid.addWidget(QLabel("模板:"), 1, 9)
        tpl_save_row = QHBoxLayout()
        tpl_save_row.setContentsMargins(0, 0, 0, 0)
        tpl_save_row.setSpacing(6)
        tpl_save_row.addWidget(self.cb_template)
        tpl_save_row.addWidget(save_hdr_btn)
        grid.addLayout(tpl_save_row, 1, 10)

        grid.setColumnStretch(1, 2)
        grid.setColumnStretch(3, 3)
        grid.setColumnStretch(4, 2)
        grid.setColumnStretch(6, 2)
        grid.setColumnStretch(8, 2)
        grid.setColumnStretch(10, 1)
        right_lay.addWidget(self.hdr_card)

        # KPI Row
        kpi_row = QHBoxLayout()
        kpi_row.setSpacing(8)
        c1, self.kpi_final = _make_kpi_card("最终合同总计 (原价含税)")
        c2, self.kpi_discount = _make_kpi_card("优惠后总价 / ΣH折后含税")
        c3, self.kpi_rate = _make_kpi_card("服务费折扣系数")
        c4, self.kpi_recognized = _make_kpi_card("累计已确认收入")
        c5, self.kpi_remaining = _make_kpi_card("剩余待确认金额")
        for c in (c1, c2, c3, c4, c5):
            kpi_row.addWidget(c, 1)
        right_lay.addLayout(kpi_row)

        # Tabs
        self.tabs = QTabWidget()
        self.pricing_tab = PricingTab(self.db, record_undo=self._record_undo_before_change)
        self.revenue_tab = RevenueTab(self.db, record_undo=self._record_undo_before_change)
        self.summary_tab = SummaryTab(self.db)

        self.pricing_tab.data_changed.connect(self._on_contract_data_changed)
        self.revenue_tab.data_changed.connect(self._on_contract_data_changed)
        self.revenue_tab.values_updated.connect(self._on_revenue_values_updated)

        self.tabs.addTab(self.pricing_tab, "1. 报价与明细（A–I列）")
        self.tabs.addTab(self.revenue_tab, "2. 月度收入确认与分组合计（J列起）")
        self.tabs.addTab(self.summary_tab, "3. 跨 Sheet 全局汇总看板")
        self.tabs.currentChanged.connect(self._on_tab_changed)
        right_lay.addWidget(self.tabs, 1)

        self.main_splitter.addWidget(right_widget)
        self.main_splitter.setSizes([280, 1180])

    def _seed_demo_if_empty(self) -> None:
        if self.db.list_workbooks():
            return
        demo_file = app_base_dir() / "demo.xlsx"
        if demo_file.exists():
            try:
                wb_id = self.db.create_workbook("示例台账 (demo.xlsx)", str(demo_file))
                contracts, _skipped = import_excel_workbook(demo_file, wb_id)
                for c in contracts:
                    self.db.save_full_contract(c)
                return
            except Exception:
                pass
        wb_id = self.db.create_workbook("默认合同台账")
        self.db.create_blank_template_contract(wb_id, "Sheet1")

    def _reload_tree(self, select_contract_id: Optional[int] = None) -> None:
        kw = self.search_edit.text().strip().lower()
        target_cid = (
            select_contract_id
            if select_contract_id is not None
            else (self.current_contract.id if self.current_contract else None)
        )

        self.tree.blockSignals(True)
        self.tree.clear()
        selected_item: Optional[QTreeWidgetItem] = None
        first_contract_item: Optional[QTreeWidgetItem] = None

        for wb in self.db.list_workbooks():
            contracts = self.db.list_contracts(wb.id)
            wb_item = QTreeWidgetItem([f"📁 {wb.name} ({len(contracts)})"])
            wb_item.setData(0, Qt.UserRole, ("workbook", wb.id))
            matched_children = 0

            for c in contracts:
                hay = f"{c.sheet_name} {c.client_name} {c.contract_no} {c.pm_name} {c.project_name} {c.status}".lower()
                if kw and kw not in hay:
                    continue
                tags = []
                if (c.template_type or "new") == "old":
                    tags.append("老")
                if c.is_package:
                    tags.append("打包")
                if c.status and c.status != "执行中":
                    tags.append(c.status)
                tag = f"[{'/'.join(tags)}] " if tags else ""
                sub = c.contract_no or c.client_name or "未命名"
                c_item = QTreeWidgetItem([f"📄 {tag}{c.sheet_name} · {sub}"])
                c_item.setToolTip(
                    0,
                    f"Sheet: {c.sheet_name}\n状态: {c.status}\n客户: {c.client_name}\n合同号: {c.contract_no}\nPM: {c.pm_name}\n项目: {c.project_name}",
                )
                c_item.setData(0, Qt.UserRole, ("contract", c.id))
                wb_item.addChild(c_item)
                matched_children += 1
                if first_contract_item is None:
                    first_contract_item = c_item
                if target_cid == c.id:
                    selected_item = c_item

            if not kw or matched_children > 0:
                self.tree.addTopLevelItem(wb_item)
                wb_item.setExpanded(True)

        self.tree.blockSignals(False)

        pick = selected_item or first_contract_item
        if pick is not None:
            self.tree.setCurrentItem(pick)
            self._load_contract(pick.data(0, Qt.UserRole)[1])
        else:
            self._load_contract(None)

    def _on_tree_selected(self) -> None:
        items = self.tree.selectedItems()
        if not items:
            return
        kind, obj_id = items[0].data(0, Qt.UserRole)
        if kind == "contract":
            self._load_contract(obj_id)

    def _load_contract(self, contract_id: Optional[int]) -> None:
        self.current_contract = self.db.get_contract(contract_id) if contract_id else None
        self._populate_header_and_kpi()
        self.pricing_tab.set_contract(self.current_contract)
        self.revenue_tab.set_contract(self.current_contract)
        self._refresh_undo_buttons()

    # ---- Undo / Redo ----

    def _record_undo_before_change(self, contract_id: int, description: str) -> None:
        snap = self.db.get_contract(contract_id)
        if snap is not None:
            self.undo_mgr.push(snap, description)
            self._refresh_undo_buttons()

    def _refresh_undo_buttons(self) -> None:
        cid = self.current_contract.id if self.current_contract else None
        u_cnt = self.undo_mgr.undo_count(cid)
        r_cnt = self.undo_mgr.redo_count(cid)
        self.btn_undo.setEnabled(u_cnt > 0)
        self.btn_redo.setEnabled(r_cnt > 0)
        if u_cnt > 0:
            desc = self.undo_mgr.peek_undo_desc(cid)
            self.btn_undo.setText(f"↩ 撤销 ({u_cnt})")
            self.btn_undo.setToolTip(f"Ctrl+Z 撤销：{desc}（最多可保留 {self.undo_mgr.max_steps} 步）")
        else:
            self.btn_undo.setText("↩ 撤销 (Ctrl+Z)")
            self.btn_undo.setToolTip(f"Ctrl+Z 撤销上一步修改（最多可保留 {self.undo_mgr.max_steps} 步）")

        if r_cnt > 0:
            desc = self.undo_mgr.peek_redo_desc(cid)
            self.btn_redo.setText(f"↪ 重做 ({r_cnt})")
            self.btn_redo.setToolTip(f"Ctrl+Y 重做：{desc}")
        else:
            self.btn_redo.setText("↪ 重做 (Ctrl+Y)")
            self.btn_redo.setToolTip("Ctrl+Y / Ctrl+Shift+Z 重做已撤销的修改")

    def _undo(self) -> None:
        if not self.current_contract:
            return
        cid = self.current_contract.id
        if not self.undo_mgr.can_undo(cid):
            self.statusBar().showMessage("当前合同没有可撤销的操作", 3000)
            return
        cur_snap = self.db.get_contract(cid)
        if cur_snap is None:
            return
        entry = self.undo_mgr.pop_undo(cur_snap)
        if entry is None:
            return
        self.db.replace_contract_snapshot(entry.snapshot)
        self._reload_tree(select_contract_id=cid)
        if self.tabs.currentWidget() == self.summary_tab:
            self.summary_tab.reload_filters()
        rem = self.undo_mgr.undo_count(cid)
        self.statusBar().showMessage(f"已撤销：{entry.description}（还可撤销 {rem} 步）", 5000)

    def _redo(self) -> None:
        if not self.current_contract:
            return
        cid = self.current_contract.id
        if not self.undo_mgr.can_redo(cid):
            self.statusBar().showMessage("当前合同没有可重做的操作", 3000)
            return
        cur_snap = self.db.get_contract(cid)
        if cur_snap is None:
            return
        entry = self.undo_mgr.pop_redo(cur_snap)
        if entry is None:
            return
        self.db.replace_contract_snapshot(entry.snapshot)
        self._reload_tree(select_contract_id=cid)
        if self.tabs.currentWidget() == self.summary_tab:
            self.summary_tab.reload_filters()
        rem = self.undo_mgr.redo_count(cid)
        self.statusBar().showMessage(f"已重做：{entry.description}（还可重做 {rem} 步）", 5000)

    def _populate_header_and_kpi(self) -> None:
        self._header_loading = True
        c = self.current_contract
        enabled = c is not None
        for w in (
            self.ed_sheet,
            self.ed_client,
            self.ed_contract_no,
            self.ed_pm,
            self.ed_project,
            self.cb_package,
            self.cb_status,
            self.cb_template,
            self.sp_discount_price,
            self.sp_tax_rate,
        ):
            w.setEnabled(enabled)

        if not c:
            for lbl in (self.kpi_final, self.kpi_discount, self.kpi_rate, self.kpi_recognized, self.kpi_remaining):
                lbl.setText("-")
            self._header_loading = False
            return

        comp = compute_contract(c)
        self.ed_sheet.setText(c.sheet_name)
        self.ed_client.setText(normalize_client_name(c.client_name))
        self.ed_contract_no.setText(c.contract_no)
        self.ed_pm.setText(c.pm_name)
        self.ed_project.setText(c.project_name)
        self.cb_package.setCurrentIndex(1 if c.is_package else 0)
        st_idx = self.cb_status.findData(c.status or "执行中")
        self.cb_status.setCurrentIndex(st_idx if st_idx >= 0 else 0)
        tpl_idx = self.cb_template.findData(c.template_type or "new")
        self.cb_template.setCurrentIndex(tpl_idx if tpl_idx >= 0 else 0)
        self.sp_discount_price.setValue(comp.discount_price)
        self.sp_tax_rate.setValue(round(c.tax_rate * 100.0, 2))

        self.kpi_final.setText(f"¥ {comp.final_contract_total:,.2f}")
        self.kpi_discount.setText(f"¥ {comp.discount_price:,.2f} / {comp.discounted_h_total:,.2f}")
        self.kpi_rate.setText(f"{comp.discount_rate:.4f}")
        self.kpi_recognized.setText(f"¥ {comp.total_recognized:,.2f}")
        if comp.remaining_total is not None:
            self.kpi_remaining.setText(f"¥ {comp.remaining_total:,.2f}")
        else:
            self.kpi_remaining.setText("-（非打包合同）")
        self._header_loading = False

    def _save_header(self) -> None:
        if self._header_loading or not self.current_contract:
            return
        c = self.current_contract
        new_sheet = self.ed_sheet.text().strip() or c.sheet_name
        new_client = normalize_client_name(self.ed_client.text().strip())
        new_no = self.ed_contract_no.text().strip()
        new_pm = self.ed_pm.text().strip()
        new_proj = self.ed_project.text().strip()
        new_pkg = bool(self.cb_package.currentData())
        new_status = str(self.cb_status.currentData() or "执行中")
        new_tpl = str(self.cb_template.currentData() or "new")
        new_dp = round(self.sp_discount_price.value(), 2)
        new_tax = round(self.sp_tax_rate.value() / 100.0, 6)

        # Skip no-op editingFinished events so undo history stays clean
        old_dp = round(c.discount_price, 2) if c.discount_price is not None else round(compute_contract(c).final_contract_total, 2)
        if (
            new_sheet == c.sheet_name
            and new_client == normalize_client_name(c.client_name)
            and new_no == c.contract_no
            and new_pm == c.pm_name
            and new_proj == c.project_name
            and new_pkg == c.is_package
            and new_status == (c.status or "执行中")
            and new_tpl == (c.template_type or "new")
            and abs(new_dp - old_dp) < 1e-6
            and abs(new_tax - c.tax_rate) < 1e-6
        ):
            return

        self._record_undo_before_change(c.id, "修改合同抬头信息")
        c.sheet_name = new_sheet
        c.client_name = new_client
        c.contract_no = new_no
        c.pm_name = new_pm
        c.project_name = new_proj
        c.is_package = new_pkg
        c.status = new_status
        c.template_type = new_tpl
        c.discount_price = new_dp
        c.tax_rate = new_tax
        self.db.update_contract_header(c)
        self._on_contract_data_changed()

    def _toggle_sidebar(self) -> None:
        if self.left_widget.isVisible():
            sizes = self.main_splitter.sizes()
            if sizes and sizes[0] > 60:
                self._saved_sidebar_width = sizes[0]
            self.left_widget.setVisible(False)
            self.btn_toggle_sidebar.setText("▶ 展开左侧栏")
        else:
            self.left_widget.setVisible(True)
            total_w = max(self.width(), 800)
            left_w = min(max(self._saved_sidebar_width, 200), total_w // 2)
            self.main_splitter.setSizes([left_w, total_w - left_w])
            self.btn_toggle_sidebar.setText("◀ 收起左侧栏")

    def _toggle_header(self) -> None:
        vis = not self.hdr_card.isVisible()
        self.hdr_card.setVisible(vis)
        self.btn_toggle_header.setText("▲ 收起抬头" if vis else "▼ 展开抬头")

    def _on_revenue_values_updated(self) -> None:
        """Lightweight KPI update after in-place RevenueTab edit (no full table rebuild)."""
        if not self.current_contract:
            return
        self._populate_header_and_kpi()
        self._refresh_undo_buttons()
        self._pricing_dirty = True

    def _on_contract_data_changed(self) -> None:
        if not self.current_contract:
            return
        cid = self.current_contract.id
        self._pricing_dirty = False
        self._reload_tree(select_contract_id=cid)
        if self.tabs.currentWidget() == self.summary_tab:
            self.summary_tab.reload_filters()

    def _on_tab_changed(self, idx: int) -> None:
        w = self.tabs.widget(idx)
        if w == self.pricing_tab and self._pricing_dirty and self.current_contract:
            self._pricing_dirty = False
            self.current_contract = self.db.get_contract(self.current_contract.id)
            self.pricing_tab.set_contract(self.current_contract)
        elif w == self.summary_tab:
            self.summary_tab.reload_filters()

    # ---- Actions ----

    def _create_workbook(self) -> None:
        name, ok = QInputDialog.getText(self, "新建工作簿", "请输入工作簿名称:")
        if ok and name.strip():
            wb_id = self.db.create_workbook(name.strip())
            cid = self.db.create_blank_template_contract(wb_id, "Sheet1")
            self._reload_tree(select_contract_id=cid)
            self.summary_tab.reload_filters()

    def _create_contract(self, workbook_id: Optional[int] = None) -> None:
        if isinstance(workbook_id, bool):
            workbook_id = None
        wb_id = workbook_id
        if wb_id is None:
            if self.current_contract:
                wb_id = self.current_contract.workbook_id
            else:
                wbs = self.db.list_workbooks()
                wb_id = wbs[0].id if wbs else self.db.create_workbook("默认合同台账")
        existing = self.db.list_contracts(wb_id)
        default_name = f"Sheet{len(existing) + 1}"
        name, ok = QInputDialog.getText(self, "新建合同 (Sheet)", "请输入 Sheet 名称:", text=default_name)
        if ok and name.strip():
            cid = self.db.create_blank_template_contract(wb_id, name.strip())
            self._reload_tree(select_contract_id=cid)
            self.summary_tab.reload_filters()

    def _import_excel(self) -> None:
        if self._import_worker is not None and self._import_worker.isRunning():
            QMessageBox.information(self, "提示", "当前已有导入任务正在后台运行，请稍候。")
            return

        # Ask the user whether to import New Template, Old Template, or Auto-detect (mixed)
        ask = QMessageBox(self)
        ask.setWindowTitle("选择导入模板类型")
        ask.setIcon(QMessageBox.Question)
        ask.setText("请选择本次要导入的 Excel 模板类型：")
        ask.setInformativeText(
            "• 新模板：B列=未税单价，C列=数量（服务费/非服务费分拆）\n"
            "• 老模板：B列=数量，C列=单价（按老项目表格逻辑计算）\n"
            "• 自动识别：工作簿同时包含新/老项目时自动分别识别\n"
            "（异构/非标准 Sheet 将提示用户并跳过，不导入系统）"
        )
        btn_new = ask.addButton("新模板", QMessageBox.AcceptRole)
        btn_old = ask.addButton("老模板", QMessageBox.AcceptRole)
        btn_auto = ask.addButton("自动识别（新/老混合）", QMessageBox.AcceptRole)
        btn_cancel = ask.addButton("取消", QMessageBox.RejectRole)
        ask.setDefaultButton(btn_auto)
        ask.exec()
        clicked = ask.clickedButton()
        if clicked is None or clicked == btn_cancel:
            return
        if clicked == btn_new:
            chosen_mode = "new"
        elif clicked == btn_old:
            chosen_mode = "old"
        else:
            chosen_mode = "auto"

        dlg = ImportExcelDialog(self.db, default_template_mode=chosen_mode, parent=self)
        if not dlg.exec():
            return

        selected_sheets = dlg.selected_sheets()
        wb_id = dlg.target_workbook_id()
        new_wb_name = dlg.new_workbook_name()
        xlsx_path = dlg.selected_path
        tpl_mode = dlg.template_mode()
        if not xlsx_path or not selected_sheets:
            return

        prog = QProgressDialog(
            f"准备后台导入 {len(selected_sheets)} 个 Sheet...",
            "取消",
            0,
            max(1, len(selected_sheets)),
            self,
        )
        prog.setWindowTitle("后台导入 Excel")
        prog.setWindowModality(Qt.NonModal)
        prog.setMinimumDuration(0)
        prog.setMinimumWidth(420)
        prog.setAutoClose(False)
        prog.setAutoReset(False)
        prog.show()
        self._import_progress = prog

        worker = ExcelImportWorker(
            db_path=self.db.db_path,
            xlsx_path=xlsx_path,
            workbook_id=wb_id,
            new_workbook_name=new_wb_name,
            sheet_names=selected_sheets,
            template_mode=tpl_mode,
            parent=self,
        )
        prog.canceled.connect(worker.requestInterruption)
        worker.progress.connect(self._on_import_progress)
        worker.finished_import.connect(self._on_import_finished)
        worker.cancelled.connect(self._on_import_cancelled)
        worker.failed.connect(self._on_import_failed)
        self._import_worker = worker
        self.statusBar().showMessage(f"正在后台线程导入 {len(selected_sheets)} 个 Sheet，前台可正常响应...")
        worker.start()

    def _cleanup_import_ui(self) -> None:
        if self._import_progress is not None:
            self._import_progress.close()
            self._import_progress = None
        if self._import_worker is not None:
            self._import_worker.wait(2000)
            self._import_worker = None

    def _on_import_progress(self, cur: int, total: int, msg: str) -> None:
        if self._import_progress is not None:
            self._import_progress.setMaximum(max(1, total))
            self._import_progress.setValue(min(cur, max(1, total)))
            self._import_progress.setLabelText(msg)
        self.statusBar().showMessage(msg)

    def _on_import_finished(self, count: int, last_cid: object, skipped: list) -> None:
        self._cleanup_import_ui()
        self._reload_tree(select_contract_id=last_cid if isinstance(last_cid, int) else None)
        self.summary_tab.reload_filters()
        if skipped:
            skip_lines = "\n".join(f"• {s_name}（{reason}）" for s_name, reason in skipped[:12])
            if len(skipped) > 12:
                skip_lines += f"\n…等共 {len(skipped)} 个"
            self.statusBar().showMessage(f"导入完成：成功 {count} 个，跳过 {len(skipped)} 个异构/不符表", 8000)
            QMessageBox.information(
                self,
                "导入完成（含跳过提示）",
                f"已成功导入 {count} 个 Sheet 至 SQLite 数据库。\n\n"
                f"以下 {len(skipped)} 个 Sheet 未导入系统：\n{skip_lines}",
            )
        else:
            self.statusBar().showMessage(f"后台导入完成：成功导入 {count} 个 Sheet", 8000)
            QMessageBox.information(
                self,
                "导入成功",
                f"已在后台线程成功导入 {count} 个 Sheet 至 SQLite 数据库。",
            )

    def _on_import_cancelled(self) -> None:
        self._cleanup_import_ui()
        self._reload_tree()
        self.summary_tab.reload_filters()
        self.statusBar().showMessage("Excel 导入已取消", 5000)

    def _on_import_failed(self, err_msg: str) -> None:
        self._cleanup_import_ui()
        self.statusBar().showMessage("Excel 导入失败", 5000)
        QMessageBox.critical(self, "导入失败", f"解析 Excel 时出错:\n{err_msg}")

    def _export_excel(self, preselect_ids: Optional[set[int]] = None) -> None:
        if self._export_worker is not None and self._export_worker.isRunning():
            QMessageBox.information(self, "提示", "当前已有导出任务正在后台运行，请稍候。")
            return
        if isinstance(preselect_ids, bool):
            preselect_ids = None
        if preselect_ids is None and self.current_contract:
            # Default: currently selected contract (user can one-click switch to full workbook or all)
            preselect_ids = {self.current_contract.id}

        dlg = ExportExcelDialog(
            self.db,
            default_contract_ids=preselect_ids,
            current_contract_id=self.current_contract.id if self.current_contract else None,
            current_workbook_id=self.current_contract.workbook_id if self.current_contract else None,
            default_dir=self._last_export_dir,
            parent=self,
        )
        if not dlg.exec():
            return
        ids = dlg.selected_contract_ids()
        if not ids:
            return
        dest = dlg.destination_path()
        self._last_export_dir = dest.parent

        prog = QProgressDialog(
            f"准备导出 {len(ids)} 个 Sheet 到 {dest.name}...",
            "取消",
            0,
            max(1, len(ids)),
            self,
        )
        prog.setWindowTitle("后台导出原样式 Excel")
        prog.setWindowModality(Qt.NonModal)
        prog.setMinimumDuration(0)
        prog.setMinimumWidth(420)
        prog.setAutoClose(False)
        prog.setAutoReset(False)
        prog.show()
        self._export_progress = prog

        worker = ExcelExportWorker(
            db_path=self.db.db_path,
            contract_ids=ids,
            dest_path=dest,
            parent=self,
        )
        prog.canceled.connect(worker.requestInterruption)
        worker.progress.connect(self._on_export_progress)
        worker.finished_export.connect(self._on_export_finished)
        worker.cancelled.connect(self._on_export_cancelled)
        worker.failed.connect(self._on_export_failed)
        self._export_worker = worker
        self.statusBar().showMessage(f"正在后台导出 {len(ids)} 个 Sheet 到 {dest}...")
        worker.start()

    def _cleanup_export_ui(self) -> None:
        if self._export_progress is not None:
            self._export_progress.close()
            self._export_progress = None
        if self._export_worker is not None:
            self._export_worker.wait(2000)
            self._export_worker = None

    def _on_export_progress(self, cur: int, total: int, msg: str) -> None:
        if self._export_progress is not None:
            self._export_progress.setMaximum(max(1, total))
            self._export_progress.setValue(min(cur, max(1, total)))
            self._export_progress.setLabelText(msg)
        self.statusBar().showMessage(msg)

    def _on_export_finished(self, count: int, saved_path: str) -> None:
        self._cleanup_export_ui()
        self.statusBar().showMessage(f"导出成功 ({count} 个 Sheet): {saved_path}", 8000)
        QMessageBox.information(
            self,
            "导出成功",
            f"已按原样式（含实时公式与分组合计列）导出 {count} 个 Sheet 至:\n{saved_path}",
        )

    def _on_export_cancelled(self) -> None:
        self._cleanup_export_ui()
        self.statusBar().showMessage("Excel 导出已取消", 5000)

    def _on_export_failed(self, err_msg: str) -> None:
        self._cleanup_export_ui()
        self.statusBar().showMessage("Excel 导出失败", 5000)
        QMessageBox.critical(self, "导出失败", f"导出 Excel 失败:\n{err_msg}")

    def _backup_db(self) -> None:
        dest, _ = QFileDialog.getSaveFileName(
            self, "备份 SQLite 数据库", "contracts_backup.db", "SQLite 数据库 (*.db)"
        )
        if not dest:
            return
        try:
            self.db.backup_to(Path(dest))
            QMessageBox.information(self, "备份成功", f"数据库已备份至:\n{dest}")
        except Exception as exc:
            QMessageBox.critical(self, "备份失败", str(exc))

    def _restore_db(self) -> None:
        src, _ = QFileDialog.getOpenFileName(
            self, "恢复 SQLite 数据库", "", "SQLite 数据库 (*.db)"
        )
        if not src:
            return
        ans = QMessageBox.warning(
            self,
            "确认恢复",
            "恢复数据库将覆盖当前全部本地数据，确定继续吗？",
            QMessageBox.Yes | QMessageBox.No,
        )
        if ans != QMessageBox.Yes:
            return
        try:
            self.db.restore_from(Path(src))
            self.undo_mgr.clear_all()
            self._reload_tree()
            self.summary_tab.reload_filters()
            QMessageBox.information(self, "恢复成功", "数据库已恢复。")
        except Exception as exc:
            QMessageBox.critical(self, "恢复失败", str(exc))

    def _show_tree_menu(self, pos) -> None:
        item = self.tree.itemAt(pos)
        if not item:
            return
        kind, obj_id = item.data(0, Qt.UserRole)
        menu = QMenu(self)

        if kind == "workbook":
            act_add = menu.addAction("+ 在此工作簿新建合同 (Sheet)")
            act_export = menu.addAction("📤 导出此工作簿全部 Sheet")
            act_rename = menu.addAction("重命名工作簿...")
            menu.addSeparator()
            act_del = menu.addAction("删除工作簿")
            chosen = menu.exec(self.tree.viewport().mapToGlobal(pos))
            if chosen == act_add:
                self._create_contract(workbook_id=obj_id)
            elif chosen == act_export:
                ids = {c.id for c in self.db.list_contracts(obj_id)}
                self._export_excel(preselect_ids=ids)
            elif chosen == act_rename:
                name, ok = QInputDialog.getText(self, "重命名工作簿", "新名称:")
                if ok and name.strip():
                    self.db.rename_workbook(obj_id, name.strip())
                    self._reload_tree()
                    self.summary_tab.reload_filters()
            elif chosen == act_del:
                if QMessageBox.question(self, "确认删除", "确定删除整个工作簿及其所有合同 Sheet 吗？") == QMessageBox.Yes:
                    self.db.delete_workbook(obj_id)
                    self._reload_tree()
                    self.summary_tab.reload_filters()

        elif kind == "contract":
            act_dup = menu.addAction("复制为新合同 (Sheet)...")
            act_export = menu.addAction("📤 仅导出此 Sheet")
            menu.addSeparator()
            act_del = menu.addAction("删除此合同")
            chosen = menu.exec(self.tree.viewport().mapToGlobal(pos))
            if chosen == act_dup:
                c = self.db.get_contract(obj_id)
                name, ok = QInputDialog.getText(
                    self, "复制合同", "新 Sheet 名称:", text=f"{c.sheet_name}_副本" if c else "新Sheet"
                )
                if ok and name.strip():
                    new_id = self.db.duplicate_contract(obj_id, name.strip())
                    self._reload_tree(select_contract_id=new_id)
                    self.summary_tab.reload_filters()
            elif chosen == act_export:
                self._export_excel(preselect_ids={obj_id})
            elif chosen == act_del:
                if QMessageBox.question(self, "确认删除", "确定删除该合同 Sheet 及其全部数据吗？") == QMessageBox.Yes:
                    self.db.delete_contract(obj_id)
                    self._reload_tree()
                    self.summary_tab.reload_filters()
