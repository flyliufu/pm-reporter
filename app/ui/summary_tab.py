"""Tab 3: Cross-Sheet / Cross-Contract Global Summary Dashboard powered by SQLite."""
from __future__ import annotations

from collections import defaultdict
from pathlib import Path
from typing import Optional

from PySide6.QtCore import Qt
from PySide6.QtGui import QBrush, QColor, QFont
from PySide6.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from app.calculator import compute_contract
from app.database import Database
from app.excel_io import export_summary_table_to_excel
from app.models import CONTRACT_STATUSES


class SummaryTab(QWidget):
    def __init__(self, db: Database, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.db = db
        self._last_headers: list[str] = []
        self._last_rows: list[list] = []

        layout = QVBoxLayout(self)
        layout.setContentsMargins(10, 10, 10, 10)
        layout.setSpacing(8)

        # Filter bar
        bar = QHBoxLayout()
        self.wb_combo = QComboBox()
        self.dim_combo = QComboBox()
        self.dim_combo.addItem("按合同 (Sheet) 汇总", "contract")
        self.dim_combo.addItem("按专题号汇总", "topic")
        self.dim_combo.addItem("按 PM 汇总", "pm")

        self.year_combo = QComboBox()
        self.status_combo = QComboBox()
        self.status_combo.addItem("全部状态", "ALL")
        self.status_combo.addItem("排除作废与终止", "ACTIVE_ONLY")
        for st in CONTRACT_STATUSES:
            self.status_combo.addItem(st, st)

        self.search_edit = QLineEdit()
        self.search_edit.setPlaceholderText("筛选 客户 / 合同号 / PM / 专题号...")
        self.search_edit.setFixedWidth(210)

        refresh_btn = QPushButton("刷新汇总")
        export_btn = QPushButton("导出汇总 Excel")
        export_btn.setProperty("class", "primary")

        self.wb_combo.currentIndexChanged.connect(self.refresh)
        self.dim_combo.currentIndexChanged.connect(self.refresh)
        self.year_combo.currentIndexChanged.connect(self.refresh)
        self.status_combo.currentIndexChanged.connect(self.refresh)
        self.search_edit.textChanged.connect(self.refresh)
        refresh_btn.clicked.connect(self.refresh)
        export_btn.clicked.connect(self._export_summary)

        bar.addWidget(QLabel("工作簿:"))
        bar.addWidget(self.wb_combo)
        bar.addWidget(QLabel("维度:"))
        bar.addWidget(self.dim_combo)
        bar.addWidget(QLabel("年份:"))
        bar.addWidget(self.year_combo)
        bar.addWidget(QLabel("状态:"))
        bar.addWidget(self.status_combo)
        bar.addWidget(self.search_edit)
        bar.addWidget(refresh_btn)
        bar.addStretch()
        bar.addWidget(export_btn)
        layout.addLayout(bar)

        # KPI strip
        kpi_frame = QFrame()
        kpi_frame.setProperty("class", "card")
        k_lay = QHBoxLayout(kpi_frame)
        k_lay.setContentsMargins(14, 8, 14, 8)
        self.lbl_count = QLabel("统计条数: 0")
        self.lbl_budget = QLabel("折后含税总额(H): ¥0.00")
        self.lbl_year_rec = QLabel("所选期确认收入: ¥0.00")
        self.lbl_all_rec = QLabel("累计已确认收入: ¥0.00")
        self.lbl_rem = QLabel("剩余待确认: ¥0.00")
        for lbl in (self.lbl_count, self.lbl_budget, self.lbl_year_rec, self.lbl_all_rec, self.lbl_rem):
            lbl.setStyleSheet("font-weight: 600; color: #1E293B; padding-right: 14px;")
            k_lay.addWidget(lbl)
        k_lay.addStretch()
        layout.addWidget(kpi_frame)

        # Table
        self.table = QTableWidget()
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.verticalHeader().setVisible(False)
        self.table.setAlternatingRowColors(True)
        layout.addWidget(self.table, 1)

    def reload_filters(self) -> None:
        self.wb_combo.blockSignals(True)
        prev_wb = self.wb_combo.currentData()
        self.wb_combo.clear()
        self.wb_combo.addItem("全部工作簿", None)
        for wb in self.db.list_workbooks():
            self.wb_combo.addItem(wb.name, wb.id)
        idx = self.wb_combo.findData(prev_wb)
        self.wb_combo.setCurrentIndex(idx if idx >= 0 else 0)
        self.wb_combo.blockSignals(False)

        # Collect years across all contracts
        years: set[str] = set()
        for c in self.db.list_contracts():
            for m in c.months:
                years.add(m[:4])
        self.year_combo.blockSignals(True)
        prev_y = self.year_combo.currentData()
        self.year_combo.clear()
        self.year_combo.addItem("全部年份", "ALL")
        for y in sorted(years):
            self.year_combo.addItem(f"{y} 年", y)
        yidx = self.year_combo.findData(prev_y)
        self.year_combo.setCurrentIndex(yidx if yidx >= 0 else 0)
        self.year_combo.blockSignals(False)
        self.refresh()

    def refresh(self) -> None:
        wb_id = self.wb_combo.currentData()
        dim = self.dim_combo.currentData() or "contract"
        yr = self.year_combo.currentData() or "ALL"
        st_filter = self.status_combo.currentData() or "ALL"
        kw = self.search_edit.text().strip().lower()

        wb_names = {w.id: w.name for w in self.db.list_workbooks()}
        contracts = [
            self.db.get_contract(c.id)
            for c in self.db.list_contracts(wb_id)
        ]
        contracts = [c for c in contracts if c is not None]
        if st_filter == "ACTIVE_ONLY":
            contracts = [c for c in contracts if c.status not in ("作废", "已终止")]
        elif st_filter != "ALL":
            contracts = [c for c in contracts if c.status == st_filter]

        # All months in filter
        all_months = sorted(
            {
                m
                for c in contracts
                for m in c.months
                if yr == "ALL" or m.startswith(f"{yr}-")
            }
        )

        rows: list[list] = []
        headers: list[str] = []

        if dim == "contract":
            headers = [
                "工作簿",
                "Sheet名",
                "状态",
                "客户名称",
                "合同号",
                "PM",
                "打包",
                "优惠后总价",
                "折后含税(ΣH)",
                "累计已确认",
                "剩余待确认",
                f"{yr}年确认合计" if yr != "ALL" else "所选期合计",
            ] + all_months

            for c in contracts:
                hay = f"{c.sheet_name} {c.status} {c.client_name} {c.contract_no} {c.pm_name} {c.project_name}".lower()
                if kw and kw not in hay:
                    continue
                comp = compute_contract(c)
                period_sum = round(sum(comp.monthly_totals.get(m, 0.0) for m in all_months), 2)
                row = [
                    wb_names.get(c.workbook_id, ""),
                    c.sheet_name,
                    c.status or "执行中",
                    c.client_name,
                    c.contract_no,
                    c.pm_name,
                    "是" if c.is_package else "否",
                    round(comp.discount_price, 2),
                    round(comp.discounted_h_total, 2),
                    round(comp.total_recognized, 2),
                    round(comp.remaining_total, 2) if comp.remaining_total is not None else "-",
                    period_sum,
                ] + [round(comp.monthly_totals.get(m, 0.0), 2) for m in all_months]
                rows.append(row)

            budget_idx, rec_idx, rem_idx, period_idx = 8, 9, 10, 11

        elif dim == "topic":
            headers = [
                "专题号",
                "涉及合同数",
                "折后含税(ΣH)",
                "累计已确认",
                "剩余待确认",
                f"{yr}年确认合计" if yr != "ALL" else "所选期合计",
            ] + all_months
            agg = defaultdict(lambda: {"contracts": set(), "h": 0.0, "rec": 0.0, "rem": 0.0, "has_pkg": False, "m": defaultdict(float)})
            for c in contracts:
                comp = compute_contract(c)
                for sec in c.sections:
                    sc = comp.sections[sec.id]
                    for item in sec.items:
                        topic = item.topic_no.strip() or "(未填写专题号)"
                        hay = f"{topic} {c.client_name} {c.contract_no} {c.pm_name}".lower()
                        if kw and kw not in hay:
                            continue
                        ci = sc.items[item.id]
                        if ci.discounted_tax_total == 0 and ci.total_recognized == 0:
                            continue
                        entry = agg[topic]
                        entry["contracts"].add(c.id)
                        entry["h"] += ci.discounted_tax_total
                        entry["rec"] += ci.total_recognized
                        if ci.remaining_budget is not None:
                            entry["rem"] += ci.remaining_budget
                            entry["has_pkg"] = True
                        for m in all_months:
                            entry["m"][m] += ci.monthly_revenue.get(m, 0.0)
            for topic, e in sorted(agg.items()):
                p_sum = round(sum(e["m"][m] for m in all_months), 2)
                rows.append(
                    [
                        topic,
                        len(e["contracts"]),
                        round(e["h"], 2),
                        round(e["rec"], 2),
                        round(e["rem"], 2) if e["has_pkg"] else "-",
                        p_sum,
                    ]
                    + [round(e["m"][m], 2) for m in all_months]
                )
            budget_idx, rec_idx, rem_idx, period_idx = 2, 3, 4, 5

        else:  # pm
            headers = [
                "PM",
                "合同数",
                "优惠后总价合计",
                "折后含税(ΣH)",
                "累计已确认",
                "剩余待确认",
                f"{yr}年确认合计" if yr != "ALL" else "所选期合计",
            ] + all_months
            agg = defaultdict(lambda: {"cnt": 0, "dp": 0.0, "h": 0.0, "rec": 0.0, "rem": 0.0, "has_pkg": False, "m": defaultdict(float)})
            for c in contracts:
                pm = c.pm_name.strip() or "(未分配PM)"
                hay = f"{pm} {c.client_name} {c.contract_no}".lower()
                if kw and kw not in hay:
                    continue
                comp = compute_contract(c)
                e = agg[pm]
                e["cnt"] += 1
                e["dp"] += comp.discount_price
                e["h"] += comp.discounted_h_total
                e["rec"] += comp.total_recognized
                if comp.remaining_total is not None:
                    e["rem"] += comp.remaining_total
                    e["has_pkg"] = True
                for m in all_months:
                    e["m"][m] += comp.monthly_totals.get(m, 0.0)
            for pm, e in sorted(agg.items()):
                p_sum = round(sum(e["m"][m] for m in all_months), 2)
                rows.append(
                    [
                        pm,
                        e["cnt"],
                        round(e["dp"], 2),
                        round(e["h"], 2),
                        round(e["rec"], 2),
                        round(e["rem"], 2) if e["has_pkg"] else "-",
                        p_sum,
                    ]
                    + [round(e["m"][m], 2) for m in all_months]
                )
            budget_idx, rec_idx, rem_idx, period_idx = 3, 4, 5, 6

        self._last_headers = headers
        self._last_rows = rows

        # Populate table + total footer row
        self.table.clear()
        self.table.setColumnCount(len(headers))
        self.table.setHorizontalHeaderLabels(headers)
        self.table.setRowCount(len(rows) + (1 if rows else 0))

        for r_idx, r_data in enumerate(rows):
            for c_idx, val in enumerate(r_data):
                if isinstance(val, float):
                    item = QTableWidgetItem(f"{val:,.2f}")
                    item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                elif isinstance(val, int):
                    item = QTableWidgetItem(str(val))
                    item.setTextAlignment(Qt.AlignCenter)
                else:
                    item = QTableWidgetItem(str(val))
                    if val == "-":
                        item.setTextAlignment(Qt.AlignCenter)
                self.table.setItem(r_idx, c_idx, item)
            self.table.setRowHeight(r_idx, 26)

        tot_budget = sum(r[budget_idx] for r in rows if isinstance(r[budget_idx], (int, float)))
        tot_rec = sum(r[rec_idx] for r in rows if isinstance(r[rec_idx], (int, float)))
        pkg_rems = [r[rem_idx] for r in rows if isinstance(r[rem_idx], (int, float))]
        tot_rem = sum(pkg_rems) if pkg_rems else None
        tot_period = sum(r[period_idx] for r in rows if isinstance(r[period_idx], (int, float)))

        if rows:
            bold = QFont()
            bold.setBold(True)
            tot_bg = QBrush(QColor("#DCECD5"))
            fr = len(rows)
            for c_idx in range(len(headers)):
                col_floats = [r[c_idx] for r in rows if isinstance(r[c_idx], float)]
                col_ints = [r[c_idx] for r in rows if isinstance(r[c_idx], int) and not isinstance(r[c_idx], bool)]
                if c_idx == 0:
                    txt = "总计"
                    align = Qt.AlignLeft | Qt.AlignVCenter
                elif c_idx == rem_idx:
                    txt = f"{tot_rem:,.2f}" if tot_rem is not None else "-"
                    align = (Qt.AlignRight | Qt.AlignVCenter) if tot_rem is not None else Qt.AlignCenter
                elif col_floats:
                    txt = f"{sum(col_floats):,.2f}"
                    align = Qt.AlignRight | Qt.AlignVCenter
                elif col_ints:
                    txt = str(sum(col_ints))
                    align = Qt.AlignCenter
                else:
                    txt = ""
                    align = Qt.AlignLeft | Qt.AlignVCenter
                it = QTableWidgetItem(txt)
                it.setFont(bold)
                it.setBackground(tot_bg)
                it.setTextAlignment(align)
                self.table.setItem(fr, c_idx, it)
            self.table.setRowHeight(fr, 29)

        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeToContents)

        self.lbl_count.setText(f"统计条数: {len(rows)}")
        self.lbl_budget.setText(f"折后含税总额(ΣH): ¥{tot_budget:,.2f}")
        self.lbl_year_rec.setText(f"所选期确认收入: ¥{tot_period:,.2f}")
        self.lbl_all_rec.setText(f"累计已确认收入: ¥{tot_rec:,.2f}")
        self.lbl_rem.setText(
            f"打包剩余待确认: ¥{tot_rem:,.2f}" if tot_rem is not None else "打包剩余待确认: -"
        )

    def _export_summary(self) -> None:
        if not self._last_rows:
            QMessageBox.information(self, "提示", "当前没有可导出的汇总数据。")
            return
        path, _ = QFileDialog.getSaveFileName(
            self, "导出汇总报表", "跨合同收入汇总.xlsx", "Excel 文件 (*.xlsx)"
        )
        if not path:
            return
        try:
            export_summary_table_to_excel(
                self._last_headers,
                self._last_rows,
                Path(path),
                title=self.dim_combo.currentText(),
            )
            QMessageBox.information(self, "导出成功", f"汇总报表已导出至:\n{path}")
        except Exception as exc:
            QMessageBox.critical(self, "导出失败", str(exc))
