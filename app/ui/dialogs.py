"""Dialogs for Excel import/export, timeline & subtotal group configuration, and section/item editing."""
from __future__ import annotations

import re
from pathlib import Path
from typing import Optional

from PySide6.QtCore import Qt
from PySide6.QtGui import QBrush, QColor
from PySide6.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QDoubleSpinBox,
    QFileDialog,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QInputDialog,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QSpinBox,
    QTableWidget,
    QTableWidgetItem,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

from app.database import Database
from app.workers import ExcelPreviewWorker
from app.models import (
    Contract,
    FEE_TYPE_LABELS,
    LineItem,
    PRICING_MODE_LABELS,
    SECTION_TYPE_LABELS,
    Section,
    SubtotalGroup,
)


class ImportExcelDialog(QDialog):
    """Select an Excel file, choose template mode (new/old/auto), reject heterogeneous sheets, and import."""

    def __init__(
        self,
        db: Database,
        default_template_mode: str = "auto",
        parent: Optional[QWidget] = None,
    ):
        super().__init__(parent)
        self.db = db
        self.selected_path: Optional[Path] = None
        self._sheet_infos: list[dict] = []
        self._sheet_checked: dict[str, bool] = {}
        self._preview_worker: Optional[ExcelPreviewWorker] = None
        self.setWindowTitle("导入 Excel（勾选需要导入的新/老模板 Sheet，异构表自动屏蔽）")
        self.resize(920, 620)

        layout = QVBoxLayout(self)

        # File chooser
        file_row = QHBoxLayout()
        self.path_edit = QLineEdit()
        self.path_edit.setPlaceholderText("请选择 .xlsx 文件...")
        self.path_edit.setReadOnly(True)
        self.browse_btn = QPushButton("选择文件...")
        self.browse_btn.setProperty("class", "primary")
        self.browse_btn.clicked.connect(self._browse)
        file_row.addWidget(QLabel("Excel 文件:"))
        file_row.addWidget(self.path_edit, 1)
        file_row.addWidget(self.browse_btn)
        layout.addLayout(file_row)

        # Background scan progress strip (visible while scanning sheets in QThread)
        scan_row = QHBoxLayout()
        self.scan_lbl = QLabel("")
        self.scan_lbl.setStyleSheet("color: #166534; font-size: 12px;")
        self.scan_bar = QProgressBar()
        self.scan_bar.setMaximumHeight(16)
        self.scan_lbl.setVisible(False)
        self.scan_bar.setVisible(False)
        scan_row.addWidget(self.scan_lbl)
        scan_row.addWidget(self.scan_bar, 1)
        layout.addLayout(scan_row)

        # Target workbook & Template mode
        wb_box = QGroupBox("导入设置（模板类型与目标工作簿）")
        wb_lay = QFormLayout(wb_box)

        self.tpl_combo = QComboBox()
        self.tpl_combo.addItem("新模板（B=未税单价, C=数量，服务费/非服务费分拆）", "new")
        self.tpl_combo.addItem("老模板（B=数量, C=单价，按老项目表格公式逻辑）", "old")
        self.tpl_combo.addItem("自动识别（同时兼容新/老模板，异构表自动跳过）", "auto")
        t_idx = self.tpl_combo.findData(default_template_mode)
        self.tpl_combo.setCurrentIndex(t_idx if t_idx >= 0 else 2)
        self.tpl_combo.currentIndexChanged.connect(self._on_template_mode_changed)

        self.wb_combo = QComboBox()
        self.wb_combo.addItem("+ 新建工作簿（按文件名自动命名）", None)
        for wb in self.db.list_workbooks():
            self.wb_combo.addItem(f"{wb.name} (ID:{wb.id})", wb.id)
        self.new_wb_edit = QLineEdit()
        self.new_wb_edit.setPlaceholderText("新建工作簿名称（留空则使用文件名）")
        self.wb_combo.currentIndexChanged.connect(
            lambda: self.new_wb_edit.setEnabled(self.wb_combo.currentData() is None)
        )
        wb_lay.addRow("导入模板:", self.tpl_combo)
        wb_lay.addRow("目标工作簿:", self.wb_combo)
        wb_lay.addRow("新工作簿名:", self.new_wb_edit)
        layout.addWidget(wb_box)

        # Unsupported / heterogeneous sheet warning banner
        self.warn_banner = QLabel("")
        self.warn_banner.setWordWrap(True)
        self.warn_banner.setStyleSheet(
            "background-color: #FEF3C7; color: #92400E; border: 1px solid #F59E0B; "
            "border-radius: 4px; padding: 6px 10px; font-size: 12px;"
        )
        self.warn_banner.setVisible(False)
        layout.addWidget(self.warn_banner)

        # Sheet selector with preview table & explicit checkboxes
        sheet_box = QGroupBox("勾选要导入的 Sheet（异构/非标准表不可勾选，不会导入系统）")
        s_lay = QVBoxLayout(sheet_box)

        btn_row = QHBoxLayout()
        sel_all = QPushButton("全选可导入项")
        sel_none = QPushButton("全不选")
        sel_invert = QPushButton("反选")
        sel_valid = QPushButton("仅选匹配模板项")
        sel_all.clicked.connect(lambda: self._set_visible_checked("all"))
        sel_none.clicked.connect(lambda: self._set_visible_checked("none"))
        sel_invert.clicked.connect(lambda: self._set_visible_checked("invert"))
        sel_valid.clicked.connect(lambda: self._set_visible_checked("valid"))

        self.filter_edit = QLineEdit()
        self.filter_edit.setPlaceholderText("筛选 Sheet名 / 客户 / 合同号 / PM...")
        self.filter_edit.setClearButtonEnabled(True)
        self.filter_edit.setFixedWidth(220)
        self.filter_edit.textChanged.connect(self._render_table)

        self.count_lbl = QLabel("已勾选 0 / 0 个 Sheet")
        self.count_lbl.setStyleSheet("font-weight: 600; color: #166534;")

        btn_row.addWidget(sel_all)
        btn_row.addWidget(sel_none)
        btn_row.addWidget(sel_invert)
        btn_row.addWidget(sel_valid)
        btn_row.addStretch()
        btn_row.addWidget(self.filter_edit)
        btn_row.addWidget(self.count_lbl)
        s_lay.addLayout(btn_row)

        self.sheet_table = QTableWidget(0, 7)
        self.sheet_table.setHorizontalHeaderLabels(
            ["导入", "Sheet 名称", "客户名称", "合同号", "PM", "打包", "模板识别"]
        )
        self.sheet_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.sheet_table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.sheet_table.verticalHeader().setVisible(False)
        self.sheet_table.setAlternatingRowColors(True)
        self.sheet_table.cellClicked.connect(self._on_row_clicked)

        hdr = self.sheet_table.horizontalHeader()
        hdr.setSectionResizeMode(QHeaderView.Interactive)
        for c_i, w in enumerate([58, 150, 200, 140, 74, 52, 190]):
            self.sheet_table.setColumnWidth(c_i, w)
        hdr.setStretchLastSection(True)
        s_lay.addWidget(self.sheet_table, 1)
        layout.addWidget(sheet_box, 1)

        self.buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        self.ok_btn = self.buttons.button(QDialogButtonBox.Ok)
        self.ok_btn.setText("开始导入 (0)")
        self.ok_btn.setProperty("class", "primary")
        self.ok_btn.setEnabled(False)
        self.buttons.button(QDialogButtonBox.Cancel).setText("取消")
        self.buttons.accepted.connect(self._validate_and_accept)
        self.buttons.rejected.connect(self.reject)
        layout.addWidget(self.buttons)

    def _stop_preview_worker(self) -> None:
        if self._preview_worker is not None and self._preview_worker.isRunning():
            self._preview_worker.requestInterruption()
            self._preview_worker.wait(3000)
        self._preview_worker = None

    def closeEvent(self, event) -> None:
        self._stop_preview_worker()
        super().closeEvent(event)

    def reject(self) -> None:
        self._stop_preview_worker()
        super().reject()

    def _browse(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self, "选择 Excel 文件", "", "Excel 文件 (*.xlsx)"
        )
        if not path:
            return
        self._stop_preview_worker()
        self.selected_path = Path(path)
        self.path_edit.setText(path)
        if not self.new_wb_edit.text().strip():
            self.new_wb_edit.setText(self.selected_path.stem)

        self._sheet_infos = []
        self._sheet_checked = {}
        self.sheet_table.setRowCount(0)
        self.ok_btn.setEnabled(False)
        self.browse_btn.setEnabled(False)
        self.scan_lbl.setText("正在后台扫描 Sheet 列表...")
        self.scan_bar.setRange(0, 0)
        self.scan_lbl.setVisible(True)
        self.scan_bar.setVisible(True)

        worker = ExcelPreviewWorker(self.selected_path, self)
        worker.progress.connect(self._on_preview_progress)
        worker.finished_preview.connect(self._on_preview_finished)
        worker.failed.connect(self._on_preview_failed)
        self._preview_worker = worker
        worker.start()

    def _on_preview_progress(self, cur: int, total: int, sname: str) -> None:
        self.scan_bar.setRange(0, max(1, total))
        self.scan_bar.setValue(cur)
        self.scan_lbl.setText(f"正在扫描 ({cur}/{total}): {sname}")

    def _is_info_eligible(self, info: dict) -> bool:
        tpl = info.get("template_type", "unsupported")
        if tpl not in ("new", "old"):
            return False
        mode = self.template_mode()
        if mode == "auto":
            return True
        return tpl == mode

    def _on_template_mode_changed(self) -> None:
        if not self._sheet_infos:
            return
        self._sheet_checked = {
            info["sheet_name"]: self._is_info_eligible(info)
            for info in self._sheet_infos
        }
        self._update_warn_banner()
        self._render_table()

    def _update_warn_banner(self) -> None:
        unsupported = [i for i in self._sheet_infos if i.get("template_type") == "unsupported"]
        if not unsupported:
            self.warn_banner.setVisible(False)
            return
        names_preview = "、".join(i["sheet_name"] for i in unsupported[:6])
        if len(unsupported) > 6:
            names_preview += f" 等 {len(unsupported)} 个"
        self.warn_banner.setText(
            f"⚠ 检测到 {len(unsupported)} 个异构/非标准 Sheet（{names_preview}），既非新模板也非老模板，已自动禁止勾选，不会导入系统。"
        )
        self.warn_banner.setVisible(True)

    def _on_preview_finished(self, infos: list) -> None:
        self.scan_lbl.setVisible(False)
        self.scan_bar.setVisible(False)
        self.browse_btn.setEnabled(True)
        self._preview_worker = None
        self._sheet_infos = infos

        self._sheet_checked = {
            info["sheet_name"]: self._is_info_eligible(info)
            for info in self._sheet_infos
        }
        self._update_warn_banner()
        self._render_table()

        unsupported = [i for i in self._sheet_infos if i.get("template_type") == "unsupported"]
        eligible = [i for i in self._sheet_infos if self._is_info_eligible(i)]
        if not eligible and self._sheet_infos:
            mode_lbl = {"new": "新模板", "old": "老模板", "auto": "新/老模板"}.get(self.template_mode(), "新/老模板")
            QMessageBox.warning(
                self,
                "未发现可导入的模板 Sheet",
                f"当前文件未检测到符合「{mode_lbl}」结构的 Sheet（异构/非标准表不予导入）。\n"
                "如需导入另一种模板，可在上方「导入模板」下拉框中切换。",
            )
        elif unsupported:
            names_preview = "\n".join(
                f"• {i['sheet_name']}（{i.get('template_reason', '异构表')}）"
                for i in unsupported[:10]
            )
            if len(unsupported) > 10:
                names_preview += f"\n…等共 {len(unsupported)} 个"
            QMessageBox.information(
                self,
                "发现异构/非标准 Sheet（将跳过不导入）",
                f"以下 {len(unsupported)} 个 Sheet 不是新模板或老模板，系统已自动过滤、不会导入：\n\n{names_preview}",
            )

    def _on_preview_failed(self, err_msg: str) -> None:
        self.scan_lbl.setVisible(False)
        self.scan_bar.setVisible(False)
        self.browse_btn.setEnabled(True)
        self._preview_worker = None
        QMessageBox.critical(self, "读取失败", f"无法读取 Excel 文件:\n{err_msg}")

    def _visible_infos(self) -> list[dict]:
        kw = self.filter_edit.text().strip().lower()
        if not kw:
            return self._sheet_infos
        res = []
        for info in self._sheet_infos:
            hay = f"{info['sheet_name']} {info['client_name']} {info['contract_no']} {info['pm_name']} {info['project_name']}".lower()
            if kw in hay:
                res.append(info)
        return res

    def _render_table(self) -> None:
        infos = self._visible_infos()
        self.sheet_table.setRowCount(len(infos))
        ok_new_fg = QBrush(QColor("#166534"))
        ok_old_fg = QBrush(QColor("#1D4ED8"))
        mismatch_fg = QBrush(QColor("#B45309"))
        err_fg = QBrush(QColor("#DC2626"))
        disabled_bg = QBrush(QColor("#F8FAFC"))

        for r, info in enumerate(infos):
            sname = info["sheet_name"]
            tpl = info.get("template_type", "unsupported")
            eligible = self._is_info_eligible(info)
            checked = eligible and self._sheet_checked.get(sname, False)

            chk = QCheckBox()
            chk.setChecked(checked)
            chk.setEnabled(eligible)
            chk.toggled.connect(lambda state, n=sname: self._on_checkbox_toggled(n, state))
            wrap = QWidget()
            w_lay = QHBoxLayout(wrap)
            w_lay.setContentsMargins(0, 0, 0, 0)
            w_lay.setAlignment(Qt.AlignCenter)
            w_lay.addWidget(chk)
            self.sheet_table.setCellWidget(r, 0, wrap)

            if tpl == "new":
                status_txt = "✓ 新模板" if eligible else "⚠ 新模板（与所选不符）"
                st_fg = ok_new_fg if eligible else mismatch_fg
            elif tpl == "old":
                status_txt = "✓ 老模板" if eligible else "⚠ 老模板（与所选不符）"
                st_fg = ok_old_fg if eligible else mismatch_fg
            else:
                reason = info.get("template_reason", "异构表")
                status_txt = f"✕ 不支持：{reason}"
                st_fg = err_fg

            vals = [
                sname,
                info["client_name"],
                info["contract_no"],
                info["pm_name"],
                "是" if info["is_package"] else "否",
                status_txt,
            ]
            for c_idx, txt in enumerate(vals, start=1):
                it = QTableWidgetItem(txt)
                if c_idx == 5:
                    it.setTextAlignment(Qt.AlignCenter)
                if c_idx == 6:
                    it.setForeground(st_fg)
                if not eligible:
                    it.setBackground(disabled_bg)
                self.sheet_table.setItem(r, c_idx, it)
            self.sheet_table.setRowHeight(r, 28)

        self._update_count()

    def _on_checkbox_toggled(self, sheet_name: str, checked: bool) -> None:
        self._sheet_checked[sheet_name] = checked
        self._update_count()

    def _on_row_clicked(self, row: int, col: int) -> None:
        if col == 0:
            return
        wrap = self.sheet_table.cellWidget(row, 0)
        if wrap is not None:
            chk = wrap.findChild(QCheckBox)
            if chk is not None and chk.isEnabled():
                chk.setChecked(not chk.isChecked())

    def _set_visible_checked(self, mode: str) -> None:
        for info in self._visible_infos():
            sname = info["sheet_name"]
            eligible = self._is_info_eligible(info)
            if not eligible:
                self._sheet_checked[sname] = False
                continue
            if mode == "all" or mode == "valid":
                self._sheet_checked[sname] = True
            elif mode == "none":
                self._sheet_checked[sname] = False
            elif mode == "invert":
                self._sheet_checked[sname] = not self._sheet_checked.get(sname, False)
        self._render_table()

    def _update_count(self) -> None:
        total = len(self._sheet_infos)
        sel = len(self.selected_sheets())
        self.count_lbl.setText(f"已勾选 {sel} / {total} 个 Sheet")
        self.ok_btn.setText(f"开始导入（已选 {sel} 个）")
        self.ok_btn.setEnabled(sel > 0)

    def _validate_and_accept(self) -> None:
        if not self.selected_path or not self.selected_path.exists():
            QMessageBox.warning(self, "提示", "请先选择一个有效的 .xlsx 文件。")
            return
        if not self.selected_sheets():
            QMessageBox.warning(self, "提示", "请至少勾选一个要导入的 Sheet。")
            return
        self.accept()

    def selected_sheets(self) -> list[str]:
        return [
            info["sheet_name"]
            for info in self._sheet_infos
            if self._is_info_eligible(info) and self._sheet_checked.get(info["sheet_name"], False)
        ]

    def template_mode(self) -> str:
        return str(self.tpl_combo.currentData() or "auto")

    def target_workbook_id(self) -> Optional[int]:
        return self.wb_combo.currentData()

    def new_workbook_name(self) -> str:
        txt = self.new_wb_edit.text().strip()
        if txt:
            return txt
        return self.selected_path.stem if self.selected_path else "新工作簿"


class ExportExcelDialog(QDialog):
    """Choose contracts (Sheets) plus save folder and file name to export into a styled multi-sheet .xlsx."""

    def __init__(
        self,
        db: Database,
        default_contract_ids: Optional[set[int]] = None,
        current_contract_id: Optional[int] = None,
        current_workbook_id: Optional[int] = None,
        default_dir: Optional[Path] = None,
        parent: Optional[QWidget] = None,
    ):
        super().__init__(parent)
        self.db = db
        self._current_cid = current_contract_id
        self._current_wb_id = current_workbook_id
        self._user_edited_filename = False
        self.setWindowTitle("导出原样式 Excel（选择 Sheet 与保存位置）")
        self.resize(880, 600)

        self._wbs = {w.id: w.name for w in self.db.list_workbooks()}
        self._contracts = self.db.list_contracts()
        self._checked: dict[int, bool] = {}
        for c in self._contracts:
            if default_contract_ids is None:
                self._checked[c.id] = True
            else:
                self._checked[c.id] = c.id in default_contract_ids

        layout = QVBoxLayout(self)

        # Save location & filename box
        save_box = QGroupBox("1. 设置保存位置与文件名")
        save_form = QFormLayout(save_box)

        dir_row = QHBoxLayout()
        init_dir = str(default_dir or Path.home())
        self.dir_edit = QLineEdit(init_dir)
        self.dir_edit.setPlaceholderText("请选择保存目录...")
        btn_dir = QPushButton("选择目录...")
        btn_dir.clicked.connect(self._browse_dir)
        dir_row.addWidget(self.dir_edit, 1)
        dir_row.addWidget(btn_dir)
        save_form.addRow("保存到目录:", dir_row)

        name_row = QHBoxLayout()
        self.name_edit = QLineEdit()
        self.name_edit.setPlaceholderText("例如：合同收入台账导出.xlsx")
        self.name_edit.textEdited.connect(self._on_name_edited)
        btn_save_as = QPushButton("另存为浏览...")
        btn_save_as.clicked.connect(self._browse_save_as)
        name_row.addWidget(self.name_edit, 1)
        name_row.addWidget(btn_save_as)
        save_form.addRow("保存文件名:", name_row)

        self.full_path_lbl = QLabel("")
        self.full_path_lbl.setStyleSheet("color: #475569; font-size: 12px;")
        save_form.addRow("完整路径:", self.full_path_lbl)
        layout.addWidget(save_box)

        # Sheet selector box
        sheet_box = QGroupBox("2. 勾选需要导出的合同 Sheet（严格保留原模板样式、配色、列宽与动态公式）")
        s_lay = QVBoxLayout(sheet_box)

        btn_row = QHBoxLayout()
        sel_all = QPushButton("全选")
        sel_none = QPushButton("全不选")
        sel_inv = QPushButton("反选")
        sel_cur = QPushButton("仅当前Sheet")
        sel_wb = QPushButton("仅当前工作簿")
        sel_all.clicked.connect(lambda: self._batch_check("all"))
        sel_none.clicked.connect(lambda: self._batch_check("none"))
        sel_inv.clicked.connect(lambda: self._batch_check("invert"))
        sel_cur.clicked.connect(lambda: self._batch_check("current"))
        sel_wb.clicked.connect(lambda: self._batch_check("workbook"))
        sel_cur.setEnabled(self._current_cid is not None)
        sel_wb.setEnabled(self._current_wb_id is not None)

        self.filter_edit = QLineEdit()
        self.filter_edit.setPlaceholderText("筛选 Sheet / 客户 / 合同号 / PM...")
        self.filter_edit.setClearButtonEnabled(True)
        self.filter_edit.setFixedWidth(210)
        self.filter_edit.textChanged.connect(self._render_table)

        self.count_lbl = QLabel("")
        self.count_lbl.setStyleSheet("font-weight: 600; color: #166534;")

        for b in (sel_all, sel_none, sel_inv, sel_cur, sel_wb):
            btn_row.addWidget(b)
        btn_row.addStretch()
        btn_row.addWidget(self.filter_edit)
        btn_row.addWidget(self.count_lbl)
        s_lay.addLayout(btn_row)

        self.table = QTableWidget(0, 7)
        self.table.setHorizontalHeaderLabels(
            ["导出", "工作簿", "Sheet 名称", "客户名称", "合同号", "PM", "打包"]
        )
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.verticalHeader().setVisible(False)
        self.table.setAlternatingRowColors(True)
        self.table.cellClicked.connect(self._on_row_clicked)
        hdr = self.table.horizontalHeader()
        hdr.setSectionResizeMode(QHeaderView.Interactive)
        for c_i, w in enumerate([56, 130, 155, 200, 145, 76, 56]):
            self.table.setColumnWidth(c_i, w)
        hdr.setStretchLastSection(True)
        s_lay.addWidget(self.table, 1)
        layout.addWidget(sheet_box, 1)

        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        self.ok_btn = buttons.button(QDialogButtonBox.Ok)
        self.ok_btn.setProperty("class", "primary")
        buttons.button(QDialogButtonBox.Cancel).setText("取消")
        buttons.accepted.connect(self._validate_and_accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

        self.dir_edit.textChanged.connect(self._update_full_path_preview)
        self.name_edit.textChanged.connect(self._update_full_path_preview)

        self._render_table()
        self._refresh_default_filename()

    def _visible_contracts(self) -> list[Contract]:
        kw = self.filter_edit.text().strip().lower()
        if not kw:
            return self._contracts
        res = []
        for c in self._contracts:
            wb_name = self._wbs.get(c.workbook_id, "")
            hay = f"{wb_name} {c.sheet_name} {c.client_name} {c.contract_no} {c.pm_name} {c.project_name}".lower()
            if kw in hay:
                res.append(c)
        return res

    def _render_table(self) -> None:
        items = self._visible_contracts()
        self.table.setRowCount(len(items))
        for r, c in enumerate(items):
            chk = QCheckBox()
            chk.setChecked(self._checked.get(c.id, False))
            chk.toggled.connect(lambda state, cid=c.id: self._on_check_toggled(cid, state))
            wrap = QWidget()
            w_lay = QHBoxLayout(wrap)
            w_lay.setContentsMargins(0, 0, 0, 0)
            w_lay.setAlignment(Qt.AlignCenter)
            w_lay.addWidget(chk)
            self.table.setCellWidget(r, 0, wrap)

            vals = [
                self._wbs.get(c.workbook_id, ""),
                c.sheet_name,
                c.client_name,
                c.contract_no,
                c.pm_name,
                "是" if c.is_package else "否",
            ]
            for c_idx, txt in enumerate(vals, start=1):
                it = QTableWidgetItem(txt)
                if c_idx == 6:
                    it.setTextAlignment(Qt.AlignCenter)
                self.table.setItem(r, c_idx, it)
            self.table.setRowHeight(r, 27)
        self._update_counts()

    def _on_check_toggled(self, cid: int, checked: bool) -> None:
        self._checked[cid] = checked
        self._update_counts()
        self._refresh_default_filename()

    def _on_row_clicked(self, row: int, col: int) -> None:
        if col == 0:
            return
        wrap = self.table.cellWidget(row, 0)
        if wrap is not None:
            chk = wrap.findChild(QCheckBox)
            if chk is not None:
                chk.setChecked(not chk.isChecked())

    def _batch_check(self, mode: str) -> None:
        if mode == "current" and self._current_cid is not None:
            for c in self._contracts:
                self._checked[c.id] = c.id == self._current_cid
        elif mode == "workbook" and self._current_wb_id is not None:
            for c in self._contracts:
                self._checked[c.id] = c.workbook_id == self._current_wb_id
        else:
            for c in self._visible_contracts():
                if mode == "all":
                    self._checked[c.id] = True
                elif mode == "none":
                    self._checked[c.id] = False
                elif mode == "invert":
                    self._checked[c.id] = not self._checked.get(c.id, False)
        self._render_table()
        self._refresh_default_filename()

    def _update_counts(self) -> None:
        sel = len(self.selected_contract_ids())
        tot = len(self._contracts)
        self.count_lbl.setText(f"已选 {sel} / {tot}")
        self.ok_btn.setText(f"开始导出（已选 {sel} 个 Sheet）")
        self.ok_btn.setEnabled(sel > 0)

    def _refresh_default_filename(self) -> None:
        if self._user_edited_filename:
            return
        sel_ids = self.selected_contract_ids()
        if len(sel_ids) == 1:
            c = next((x for x in self._contracts if x.id == sel_ids[0]), None)
            base = re.sub(r'[\\/:*?"<>|]', "_", (c.sheet_name if c else "导出合同"))
            self.name_edit.setText(f"{base}.xlsx")
        elif len(sel_ids) > 1:
            wb_ids = {x.workbook_id for x in self._contracts if x.id in sel_ids}
            if len(wb_ids) == 1:
                wb_name = re.sub(r'[\\/:*?"<>|]', "_", self._wbs.get(next(iter(wb_ids)), "合同台账"))
                self.name_edit.setText(f"{wb_name}_导出.xlsx")
            else:
                self.name_edit.setText("合同收入台账导出.xlsx")
        else:
            self.name_edit.setText("合同收入台账导出.xlsx")
        self._update_full_path_preview()

    def _on_name_edited(self) -> None:
        self._user_edited_filename = bool(self.name_edit.text().strip())

    def _browse_dir(self) -> None:
        d = QFileDialog.getExistingDirectory(self, "选择导出保存目录", self.dir_edit.text().strip() or str(Path.home()))
        if d:
            self.dir_edit.setText(d)

    def _browse_save_as(self) -> None:
        init_path = str(self.destination_path())
        path, _ = QFileDialog.getSaveFileName(
            self, "选择导出保存位置和文件名", init_path, "Excel 文件 (*.xlsx)"
        )
        if path:
            p = Path(path)
            self.dir_edit.setText(str(p.parent))
            self._user_edited_filename = True
            self.name_edit.setText(p.name if p.suffix.lower() == ".xlsx" else f"{p.name}.xlsx")

    def destination_path(self) -> Path:
        folder = Path(self.dir_edit.text().strip() or str(Path.home()))
        fname = self.name_edit.text().strip() or "合同收入台账导出.xlsx"
        fname = re.sub(r'[\\/:*?"<>|]', "_", fname)
        if not fname.lower().endswith(".xlsx"):
            fname += ".xlsx"
        return folder / fname

    def _update_full_path_preview(self) -> None:
        self.full_path_lbl.setText(str(self.destination_path()))

    def _validate_and_accept(self) -> None:
        if not self.selected_contract_ids():
            QMessageBox.warning(self, "提示", "请至少勾选一个要导出的合同 Sheet。")
            return
        if not self.dir_edit.text().strip():
            QMessageBox.warning(self, "提示", "请选择保存目录。")
            return
        if not self.name_edit.text().strip():
            QMessageBox.warning(self, "提示", "请输入保存文件名。")
            return
        dest = self.destination_path()
        if dest.exists():
            ans = QMessageBox.question(
                self,
                "文件已存在",
                f"文件已存在：\n{dest}\n\n确定覆盖原文件吗？",
                QMessageBox.Yes | QMessageBox.No,
            )
            if ans != QMessageBox.Yes:
                return
        self.accept()

    def selected_contract_ids(self) -> list[int]:
        return [c.id for c in self._contracts if self._checked.get(c.id, False)]


class TimelineSubtotalDialog(QDialog):
    """Configure month columns and multiple custom grouped subtotal columns (分组合计)."""

    def __init__(
        self,
        months: list[str],
        subtotal_groups: list[SubtotalGroup],
        parent: Optional[QWidget] = None,
    ):
        super().__init__(parent)
        self.setWindowTitle("配置月份轴与分组合计列")
        self.resize(780, 540)

        self.months = list(months)
        self.groups: list[SubtotalGroup] = [
            SubtotalGroup(
                id=g.id,
                contract_id=g.contract_id,
                name=g.name,
                after_ym=g.after_ym,
                months=list(g.months),
                sort_order=idx,
            )
            for idx, g in enumerate(subtotal_groups)
        ]

        root = QVBoxLayout(self)
        body = QHBoxLayout()

        # Left: Month list
        left_box = QGroupBox("1. 月份时间轴 (YYYY-MM)")
        l_lay = QVBoxLayout(left_box)
        self.month_list = QListWidget()
        l_lay.addWidget(self.month_list, 1)

        m_btns = QHBoxLayout()
        add_m = QPushButton("+ 单月")
        add_y = QPushButton("+ 整年(12个月)")
        del_m = QPushButton("删除月")
        add_m.clicked.connect(self._add_month)
        add_y.clicked.connect(self._add_year)
        del_m.clicked.connect(self._delete_month)
        m_btns.addWidget(add_m)
        m_btns.addWidget(add_y)
        m_btns.addWidget(del_m)
        l_lay.addLayout(m_btns)
        body.addWidget(left_box, 2)

        # Right: Subtotal groups
        right_box = QGroupBox("2. 分组合计列（导出时按配置插入多个合计列）")
        r_lay = QVBoxLayout(right_box)

        g_top = QHBoxLayout()
        self.group_list = QListWidget()
        self.group_list.currentRowChanged.connect(self._on_group_selected)
        g_top.addWidget(self.group_list, 1)

        g_btns = QVBoxLayout()
        add_g = QPushButton("+ 新增合计列")
        del_g = QPushButton("删除合计列")
        up_g = QPushButton("上移")
        dn_g = QPushButton("下移")
        add_g.clicked.connect(self._add_group)
        del_g.clicked.connect(self._delete_group)
        up_g.clicked.connect(lambda: self._move_group(-1))
        dn_g.clicked.connect(lambda: self._move_group(1))
        for b in (add_g, del_g, up_g, dn_g):
            g_btns.addWidget(b)
        g_btns.addStretch()
        g_top.addLayout(g_btns)
        r_lay.addLayout(g_top, 2)

        # Group editor
        self.editor_box = QGroupBox("当前合计列设置")
        ed_lay = QFormLayout(self.editor_box)
        self.g_name_edit = QLineEdit()
        self.g_name_edit.textEdited.connect(self._save_current_group_fields)
        self.g_after_combo = QComboBox()
        self.g_after_combo.currentIndexChanged.connect(self._save_current_group_fields)

        ed_lay.addRow("合计列标题:", self.g_name_edit)
        ed_lay.addRow("插入在某月之后:", self.g_after_combo)

        quick_row = QHBoxLayout()
        quick_year_btn = QPushButton("按年份快选...")
        quick_all_btn = QPushButton("全选月份")
        quick_clear_btn = QPushButton("清空")
        quick_year_btn.clicked.connect(self._quick_select_year)
        quick_all_btn.clicked.connect(lambda: self._set_group_months_checked(True))
        quick_clear_btn.clicked.connect(lambda: self._set_group_months_checked(False))
        quick_row.addWidget(quick_year_btn)
        quick_row.addWidget(quick_all_btn)
        quick_row.addWidget(quick_clear_btn)
        quick_row.addStretch()
        ed_lay.addRow("汇总月份快选:", quick_row)

        self.g_months_list = QListWidget()
        self.g_months_list.itemChanged.connect(self._save_current_group_fields)
        ed_lay.addRow("包含月份:", self.g_months_list)

        r_lay.addWidget(self.editor_box, 3)
        body.addWidget(right_box, 3)
        root.addLayout(body, 1)

        self.apply_all_chk = QCheckBox("同步将此月份轴和分组合计配置应用到当前工作簿下所有 Sheet")
        root.addWidget(self.apply_all_chk)

        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.button(QDialogButtonBox.Ok).setText("保存配置")
        buttons.button(QDialogButtonBox.Cancel).setText("取消")
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        root.addWidget(buttons)

        self._loading = False
        self._refresh_months_ui()
        self._refresh_groups_ui()
        if self.groups:
            self.group_list.setCurrentRow(0)
        else:
            self.editor_box.setEnabled(False)

    def _refresh_months_ui(self) -> None:
        self.months = sorted(set(self.months))
        self.month_list.clear()
        for m in self.months:
            self.month_list.addItem(m)

        # Rebuild after_ym combo & group month checkboxes
        self._loading = True
        cur_after = self.g_after_combo.currentData()
        self.g_after_combo.clear()
        for m in self.months:
            self.g_after_combo.addItem(f"{m} 之后", m)
        self.g_after_combo.addItem("所有月份最末尾", "")
        idx = self.g_after_combo.findData(cur_after)
        if idx >= 0:
            self.g_after_combo.setCurrentIndex(idx)
        self._loading = False
        self._on_group_selected(self.group_list.currentRow())

    def _refresh_groups_ui(self) -> None:
        cur = self.group_list.currentRow()
        self.group_list.blockSignals(True)
        self.group_list.clear()
        for g in self.groups:
            pos = f"{g.after_ym}后" if g.after_ym else "末尾"
            self.group_list.addItem(f"{g.name}（{pos}，含 {len(g.months)} 个月）")
        self.group_list.blockSignals(False)
        if 0 <= cur < len(self.groups):
            self.group_list.setCurrentRow(cur)

    def _add_month(self) -> None:
        text, ok = QInputDialog.getText(
            self, "添加单月", "请输入年月（格式 YYYY-MM，如 2027-01）:"
        )
        if not ok:
            return
        m = re.match(r"^\s*(\d{4})-(\d{1,2})\s*$", text)
        if not m:
            QMessageBox.warning(self, "格式错误", "请使用 YYYY-MM 格式，例如 2027-01。")
            return
        ym = f"{int(m.group(1)):04d}-{int(m.group(2)):02d}"
        if ym not in self.months:
            self.months.append(ym)
            self._refresh_months_ui()

    def _add_year(self) -> None:
        year, ok = QInputDialog.getInt(
            self, "批量添加年份", "请输入要添加的年份（自动添加 01~12 月）:", 2027, 2020, 2050
        )
        if not ok:
            return
        for mm in range(1, 13):
            ym = f"{year:04d}-{mm:02d}"
            if ym not in self.months:
                self.months.append(ym)
        self._refresh_months_ui()

    def _delete_month(self) -> None:
        item = self.month_list.currentItem()
        if not item:
            return
        ym = item.text()
        if len(self.months) <= 1:
            QMessageBox.warning(self, "提示", "至少保留一个月份。")
            return
        self.months.remove(ym)
        for g in self.groups:
            if ym in g.months:
                g.months.remove(ym)
            if g.after_ym == ym:
                g.after_ym = self.months[-1] if self.months else ""
        self._refresh_months_ui()
        self._refresh_groups_ui()

    def _add_group(self) -> None:
        last_ym = self.months[-1] if self.months else ""
        g = SubtotalGroup(
            id=0,
            contract_id=0,
            name=f"分组合计 {len(self.groups) + 1}",
            after_ym=last_ym,
            months=[],
            sort_order=len(self.groups),
        )
        self.groups.append(g)
        self._refresh_groups_ui()
        self.group_list.setCurrentRow(len(self.groups) - 1)

    def _delete_group(self) -> None:
        row = self.group_list.currentRow()
        if 0 <= row < len(self.groups):
            self.groups.pop(row)
            self._refresh_groups_ui()
            if self.groups:
                self.group_list.setCurrentRow(min(row, len(self.groups) - 1))
            else:
                self.editor_box.setEnabled(False)

    def _move_group(self, delta: int) -> None:
        row = self.group_list.currentRow()
        nxt = row + delta
        if 0 <= row < len(self.groups) and 0 <= nxt < len(self.groups):
            self.groups[row], self.groups[nxt] = self.groups[nxt], self.groups[row]
            self._refresh_groups_ui()
            self.group_list.setCurrentRow(nxt)

    def _on_group_selected(self, row: int) -> None:
        if row < 0 or row >= len(self.groups):
            self.editor_box.setEnabled(False)
            return
        self.editor_box.setEnabled(True)
        g = self.groups[row]
        self._loading = True
        self.g_name_edit.setText(g.name)
        idx = self.g_after_combo.findData(g.after_ym)
        self.g_after_combo.setCurrentIndex(idx if idx >= 0 else self.g_after_combo.count() - 1)
        self.g_months_list.clear()
        g_set = set(g.months)
        for m in self.months:
            it = QListWidgetItem(m)
            it.setFlags(it.flags() | Qt.ItemIsUserCheckable)
            it.setCheckState(Qt.Checked if m in g_set else Qt.Unchecked)
            self.g_months_list.addItem(it)
        self._loading = False

    def _save_current_group_fields(self) -> None:
        if self._loading:
            return
        row = self.group_list.currentRow()
        if row < 0 or row >= len(self.groups):
            return
        g = self.groups[row]
        g.name = self.g_name_edit.text().strip() or "合计"
        g.after_ym = self.g_after_combo.currentData() or ""
        selected_m = []
        for i in range(self.g_months_list.count()):
            it = self.g_months_list.item(i)
            if it.checkState() == Qt.Checked:
                selected_m.append(it.text())
        g.months = selected_m
        pos = f"{g.after_ym}后" if g.after_ym else "末尾"
        self.group_list.item(row).setText(f"{g.name}（{pos}，含 {len(g.months)} 个月）")

    def _quick_select_year(self) -> None:
        years = sorted({m[:4] for m in self.months})
        if not years:
            return
        yr, ok = QInputDialog.getItem(self, "按年份快选", "选择要勾选的年份:", years, len(years) - 1, False)
        if not ok:
            return
        self._loading = True
        for i in range(self.g_months_list.count()):
            it = self.g_months_list.item(i)
            it.setCheckState(Qt.Checked if it.text().startswith(f"{yr}-") else Qt.Unchecked)
        self._loading = False
        self._save_current_group_fields()

    def _set_group_months_checked(self, checked: bool) -> None:
        self._loading = True
        state = Qt.Checked if checked else Qt.Unchecked
        for i in range(self.g_months_list.count()):
            self.g_months_list.item(i).setCheckState(state)
        self._loading = False
        self._save_current_group_fields()


class SectionEditDialog(QDialog):
    """Add or edit a contract fee section."""

    def __init__(self, section: Optional[Section] = None, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle("编辑费用模块" if section else "新增费用模块")
        self.resize(440, 290)
        self.section = section

        lay = QFormLayout(self)
        self.type_combo = QComboBox()
        for k, v in SECTION_TYPE_LABELS.items():
            self.type_combo.addItem(v, k)
        self.title_edit = QLineEdit()
        self.matrix_edit = QLineEdit()
        self.col_a_edit = QLineEdit("工作内容")
        self.col_b_edit = QLineEdit("未税单价              （个/元；mL/元）")
        self.col_c_edit = QLineEdit("数量")

        if section:
            idx = self.type_combo.findData(section.section_type)
            if idx >= 0:
                self.type_combo.setCurrentIndex(idx)
            self.title_edit.setText(section.title)
            self.matrix_edit.setText(section.matrix_type)
            self.col_a_edit.setText(section.col_a_header)
            self.col_b_edit.setText(section.col_b_header)
            self.col_c_edit.setText(section.col_c_header)

        self.type_combo.currentIndexChanged.connect(self._on_type_changed)
        self._on_type_changed()

        lay.addRow("模块类型:", self.type_combo)
        lay.addRow("指标/模块名:", self.title_edit)
        lay.addRow("基质类型:", self.matrix_edit)
        lay.addRow("A列表头:", self.col_a_edit)
        lay.addRow("B列表头:", self.col_b_edit)
        lay.addRow("C列表头:", self.col_c_edit)

        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        lay.addRow(buttons)

    def _on_type_changed(self) -> None:
        st = self.type_combo.currentData()
        self.matrix_edit.setEnabled(st == "assay")
        if not self.section:
            if st == "blood_kit":
                self.title_edit.setText("采血包&手册")
                self.col_a_edit.setText("试剂/耗材名称*每样本使用数量")
                self.col_b_edit.setText("未税单价（元/个）")
                self.col_c_edit.setText("样本数量")
            elif st == "reagent":
                self.title_edit.setText("试剂&耗材")
                self.col_a_edit.setText("工作内容")
                self.col_b_edit.setText("未税单价（元）")
                self.col_c_edit.setText("数量")
            elif st == "other":
                self.title_edit.setText("其他费用")
                self.col_a_edit.setText("项目")
                self.col_b_edit.setText("单价（元）")
                self.col_c_edit.setText("数量")

    def to_section(self, contract_id: int) -> Section:
        return Section(
            id=self.section.id if self.section else 0,
            contract_id=contract_id,
            section_type=self.type_combo.currentData(),
            title=self.title_edit.text().strip() or "未命名模块",
            matrix_type=self.matrix_edit.text().strip() if self.type_combo.currentData() == "assay" else "",
            col_a_header=self.col_a_edit.text().strip() or "工作内容",
            col_b_header=self.col_b_edit.text() or "未税单价（元）",
            col_c_header=self.col_c_edit.text().strip() or "数量",
        )


class LineItemEditDialog(QDialog):
    """Add or edit a quotation line item."""

    def __init__(self, item: Optional[LineItem] = None, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle("编辑费用明细" if item else "新增费用明细")
        self.resize(480, 400)
        self.item = item

        lay = QFormLayout(self)
        self.name_edit = QLineEdit()
        self.fee_combo = QComboBox()
        for k, v in FEE_TYPE_LABELS.items():
            self.fee_combo.addItem(v, k)
        self.mode_combo = QComboBox()
        for k, v in PRICING_MODE_LABELS.items():
            self.mode_combo.addItem(v, k)

        self.unit_spin = QDoubleSpinBox()
        self.unit_spin.setRange(0, 1e10)
        self.unit_spin.setDecimals(2)

        self.qty_spin = QDoubleSpinBox()
        self.qty_spin.setRange(0, 1e10)
        self.qty_spin.setDecimals(2)

        self.direct_spin = QDoubleSpinBox()
        self.direct_spin.setRange(0, 1e10)
        self.direct_spin.setDecimals(2)

        self.direct_tax_unit_spin = QDoubleSpinBox()
        self.direct_tax_unit_spin.setRange(0, 1e10)
        self.direct_tax_unit_spin.setDecimals(2)

        self.topic_edit = QLineEdit()
        self.remark_edit = QTextEdit()
        self.remark_edit.setMaximumHeight(90)

        if item:
            self.name_edit.setText(item.name)
            self.fee_combo.setCurrentIndex(max(0, self.fee_combo.findData(item.fee_type)))
            self.mode_combo.setCurrentIndex(max(0, self.mode_combo.findData(item.pricing_mode)))
            self.unit_spin.setValue(item.unit_price)
            self.qty_spin.setValue(item.quantity)
            self.direct_spin.setValue(item.direct_untaxed_total)
            self.direct_tax_unit_spin.setValue(item.direct_tax_unit_price)
            self.topic_edit.setText(item.topic_no)
            self.remark_edit.setPlainText(item.remark)

        self.mode_combo.currentIndexChanged.connect(self._sync_mode)
        self._sync_mode()

        lay.addRow("工作内容/项目:", self.name_edit)
        lay.addRow("费用归类:", self.fee_combo)
        lay.addRow("计价模式:", self.mode_combo)
        lay.addRow("未税单价(B):", self.unit_spin)
        lay.addRow("数量(C):", self.qty_spin)
        lay.addRow("直接未税总价(D):", self.direct_spin)
        lay.addRow("直接折后含税单价(G):", self.direct_tax_unit_spin)
        lay.addRow("专题号(I):", self.topic_edit)
        lay.addRow("备注(E):", self.remark_edit)

        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        lay.addRow(buttons)

    def _sync_mode(self) -> None:
        m = self.mode_combo.currentData()
        self.unit_spin.setEnabled(m == "unit")
        self.qty_spin.setEnabled(m == "unit")
        self.direct_spin.setEnabled(m == "lump_sum")
        self.direct_tax_unit_spin.setEnabled(m == "direct_tax_unit")

    def to_item(self, section_id: int) -> LineItem:
        return LineItem(
            id=self.item.id if self.item else 0,
            section_id=section_id,
            name=self.name_edit.text().strip() or "未命名明细",
            fee_type=self.fee_combo.currentData(),
            pricing_mode=self.mode_combo.currentData(),
            unit_price=self.unit_spin.value(),
            quantity=self.qty_spin.value(),
            direct_untaxed_total=self.direct_spin.value(),
            direct_tax_unit_price=self.direct_tax_unit_spin.value(),
            remark=self.remark_edit.toPlainText().strip(),
            topic_no=self.topic_edit.text().strip(),
        )


class QuickAddMonthsDialog(QDialog):
    """Fast dialog for adding a single month or a continuous month range directly from RevenueTab."""

    def __init__(self, existing_months: list[str], parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle("添加月份")
        self.resize(440, 260)
        self.existing_set = set(existing_months)

        # Default to the next month after the last existing month
        def_y, def_m = 2027, 1
        if existing_months:
            last = sorted(existing_months)[-1]
            m = re.match(r"^(\d{4})-(\d{2})$", last)
            if m:
                ly, lm = int(m.group(1)), int(m.group(2))
                def_y, def_m = (ly + 1, 1) if lm == 12 else (ly, lm + 1)

        root = QVBoxLayout(self)
        form = QFormLayout()

        # Start YM
        start_row = QHBoxLayout()
        self.start_y = QSpinBox()
        self.start_y.setRange(2020, 2050)
        self.start_y.setValue(def_y)
        self.start_m = QSpinBox()
        self.start_m.setRange(1, 12)
        self.start_m.setValue(def_m)
        start_row.addWidget(self.start_y)
        start_row.addWidget(QLabel("年"))
        start_row.addWidget(self.start_m)
        start_row.addWidget(QLabel("月"))
        start_row.addStretch()
        form.addRow("起始月份:", start_row)

        # End YM
        end_row = QHBoxLayout()
        self.end_y = QSpinBox()
        self.end_y.setRange(2020, 2050)
        self.end_y.setValue(def_y)
        self.end_m = QSpinBox()
        self.end_m.setRange(1, 12)
        self.end_m.setValue(def_m)
        btn_full_year = QPushButton("填满该整年(1-12月)")
        btn_full_year.clicked.connect(self._fill_full_year)
        end_row.addWidget(self.end_y)
        end_row.addWidget(QLabel("年"))
        end_row.addWidget(self.end_m)
        end_row.addWidget(QLabel("月"))
        end_row.addWidget(btn_full_year)
        end_row.addStretch()
        form.addRow("结束月份:", end_row)

        root.addLayout(form)

        self.preview_lbl = QLabel("")
        self.preview_lbl.setStyleSheet("color: #166534; font-weight: 600; padding: 4px 0;")
        self.preview_lbl.setWordWrap(True)
        root.addWidget(self.preview_lbl)

        self.auto_year_subtotal_chk = QCheckBox("为新增年份自动添加/更新「YYYY年收入 合计」列")
        self.auto_year_subtotal_chk.setChecked(True)
        self.sync_workbook_chk = QCheckBox("同步添加到当前工作簿下所有 Sheet")
        root.addWidget(self.auto_year_subtotal_chk)
        root.addWidget(self.sync_workbook_chk)

        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.button(QDialogButtonBox.Ok).setText("确认添加")
        buttons.button(QDialogButtonBox.Cancel).setText("取消")
        buttons.accepted.connect(self._validate_and_accept)
        buttons.rejected.connect(self.reject)
        root.addWidget(buttons)

        for sp in (self.start_y, self.start_m, self.end_y, self.end_m):
            sp.valueChanged.connect(self._update_preview)
        self._update_preview()

    def _fill_full_year(self) -> None:
        yr = self.start_y.value()
        self.start_m.setValue(1)
        self.end_y.setValue(yr)
        self.end_m.setValue(12)

    def new_months(self) -> list[str]:
        s_idx = self.start_y.value() * 12 + (self.start_m.value() - 1)
        e_idx = self.end_y.value() * 12 + (self.end_m.value() - 1)
        if e_idx < s_idx:
            return []
        res = []
        for idx in range(s_idx, e_idx + 1):
            y, m0 = divmod(idx, 12)
            ym = f"{y:04d}-{m0 + 1:02d}"
            if ym not in self.existing_set:
                res.append(ym)
        return res

    def _update_preview(self) -> None:
        s_idx = self.start_y.value() * 12 + (self.start_m.value() - 1)
        e_idx = self.end_y.value() * 12 + (self.end_m.value() - 1)
        if e_idx < s_idx:
            self.preview_lbl.setStyleSheet("color: #B91C1C; font-weight: 600;")
            self.preview_lbl.setText("结束月份不能早于起始月份。")
            return
        added = self.new_months()
        if not added:
            self.preview_lbl.setStyleSheet("color: #B45309; font-weight: 600;")
            self.preview_lbl.setText("所选范围内的月份均已存在，没有新增月份。")
            return
        self.preview_lbl.setStyleSheet("color: #166534; font-weight: 600;")
        if len(added) == 1:
            self.preview_lbl.setText(f"将新增 1 个月：{added[0]}")
        else:
            self.preview_lbl.setText(f"将新增 {len(added)} 个月：{added[0]} ~ {added[-1]}")

    def _validate_and_accept(self) -> None:
        if not self.new_months():
            QMessageBox.warning(self, "提示", "请选择至少一个尚未存在的有效月份。")
            return
        self.accept()
