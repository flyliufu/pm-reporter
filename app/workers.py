"""Background QThread workers for non-blocking Excel sheet scanning and importing."""
from __future__ import annotations

from pathlib import Path
from typing import Optional

from PySide6.QtCore import QThread, Signal

from app.database import Database
from app.excel_io import export_contracts_to_excel, import_excel_workbook, preview_excel_sheets


class ExcelPreviewWorker(QThread):
    """Scans all sheets in an Excel workbook in a background thread."""

    progress = Signal(int, int, str)  # current, total, sheet_name
    finished_preview = Signal(list)
    failed = Signal(str)

    def __init__(self, xlsx_path: Path, parent=None):
        super().__init__(parent)
        self.xlsx_path = Path(xlsx_path)

    def run(self) -> None:
        try:
            infos = preview_excel_sheets(
                self.xlsx_path,
                progress_cb=lambda cur, tot, name: self.progress.emit(cur, tot, name),
                should_cancel=self.isInterruptionRequested,
            )
            if not self.isInterruptionRequested():
                self.finished_preview.emit(infos)
        except Exception as exc:
            if not self.isInterruptionRequested():
                self.failed.emit(str(exc))


class ExcelImportWorker(QThread):
    """Parses selected Excel sheets and writes them into SQLite inside a background thread."""

    progress = Signal(int, int, str)  # current, total, status_text
    finished_import = Signal(int, object, list)  # imported_count, last_contract_id, skipped_sheets
    cancelled = Signal()
    failed = Signal(str)

    def __init__(
        self,
        db_path: Path,
        xlsx_path: Path,
        workbook_id: Optional[int],
        new_workbook_name: str,
        sheet_names: list[str],
        template_mode: str = "auto",
        parent=None,
    ):
        super().__init__(parent)
        self.db_path = Path(db_path)
        self.xlsx_path = Path(xlsx_path)
        self.workbook_id = workbook_id
        self.new_workbook_name = new_workbook_name
        self.sheet_names = list(sheet_names)
        self.template_mode = template_mode

    def run(self) -> None:
        worker_db: Optional[Database] = None
        try:
            total = max(1, len(self.sheet_names))
            contracts, skipped = import_excel_workbook(
                self.xlsx_path,
                workbook_id=self.workbook_id or 0,
                sheet_names=self.sheet_names,
                template_mode=self.template_mode,
                progress_cb=lambda cur, tot, msg: self.progress.emit(cur, max(1, tot), msg),
                should_cancel=self.isInterruptionRequested,
            )
            if self.isInterruptionRequested():
                self.cancelled.emit()
                return

            if not contracts:
                self.finished_import.emit(0, None, skipped)
                return

            self.progress.emit(total, total, f"正在写入 SQLite 数据库（共 {len(contracts)} 个 Sheet）...")
            worker_db = Database(self.db_path)
            wb_id = self.workbook_id
            if wb_id is None:
                wb_id = worker_db.create_workbook(self.new_workbook_name, str(self.xlsx_path))

            last_cid: Optional[int] = None
            for idx, c in enumerate(contracts, start=1):
                if self.isInterruptionRequested():
                    self.cancelled.emit()
                    return
                c.workbook_id = wb_id
                last_cid = worker_db.save_full_contract(c)
                self.progress.emit(
                    idx,
                    max(1, len(contracts)),
                    f"正在保存至数据库 ({idx}/{len(contracts)}): {c.sheet_name}",
                )

            self.finished_import.emit(len(contracts), last_cid, skipped)
        except Exception as exc:
            if not self.isInterruptionRequested():
                self.failed.emit(str(exc))
        finally:
            if worker_db is not None:
                worker_db.close()


class ExcelExportWorker(QThread):
    """Exports selected contracts from SQLite to a styled multi-sheet Excel file in background."""

    progress = Signal(int, int, str)  # current, total, status_text
    finished_export = Signal(int, str)  # exported_count, saved_path
    cancelled = Signal()
    failed = Signal(str)

    def __init__(self, db_path: Path, contract_ids: list[int], dest_path: Path, parent=None):
        super().__init__(parent)
        self.db_path = Path(db_path)
        self.contract_ids = list(contract_ids)
        self.dest_path = Path(dest_path)

    def run(self) -> None:
        worker_db: Optional[Database] = None
        try:
            total = max(1, len(self.contract_ids))
            self.progress.emit(0, total, f"正在从数据库读取 {len(self.contract_ids)} 个 Sheet...")
            worker_db = Database(self.db_path)
            contracts = []
            for cid in self.contract_ids:
                if self.isInterruptionRequested():
                    self.cancelled.emit()
                    return
                c = worker_db.get_contract(cid)
                if c is not None:
                    contracts.append(c)

            if not contracts:
                self.failed.emit("未找到可导出的合同数据。")
                return

            dest = self.dest_path
            if dest.suffix.lower() != ".xlsx":
                dest = dest.with_suffix(".xlsx")

            saved = export_contracts_to_excel(
                contracts,
                dest,
                progress_cb=lambda cur, tot, msg: self.progress.emit(cur, max(1, tot), msg),
                should_cancel=self.isInterruptionRequested,
            )
            if not saved or self.isInterruptionRequested():
                self.cancelled.emit()
                return
            self.finished_export.emit(len(contracts), str(dest))
        except Exception as exc:
            if not self.isInterruptionRequested():
                self.failed.emit(str(exc))
        finally:
            if worker_db is not None:
                worker_db.close()
