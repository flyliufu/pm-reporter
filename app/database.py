"""SQLite repository for multi-workbook, multi-sheet contracts and monthly revenue data."""
from __future__ import annotations

import json
import sqlite3
from datetime import datetime
from pathlib import Path
from typing import Optional

from app.models import (
    Contract,
    DEFAULT_MONTHS,
    LineItem,
    Section,
    SubtotalGroup,
    Workbook,
    infer_contract_status,
    normalize_client_name,
)


SCHEMA_SQL = """
PRAGMA foreign_keys = ON;

CREATE TABLE IF NOT EXISTS workbooks (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT NOT NULL,
    source_file TEXT NOT NULL DEFAULT '',
    notes TEXT NOT NULL DEFAULT '',
    created_at TEXT NOT NULL,
    updated_at TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS contracts (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    workbook_id INTEGER NOT NULL REFERENCES workbooks(id) ON DELETE CASCADE,
    sheet_name TEXT NOT NULL,
    sort_order INTEGER NOT NULL DEFAULT 0,
    client_name TEXT NOT NULL DEFAULT '',
    contract_no TEXT NOT NULL DEFAULT '',
    is_package INTEGER NOT NULL DEFAULT 0,
    pm_name TEXT NOT NULL DEFAULT '',
    project_name TEXT NOT NULL DEFAULT '',
    status TEXT NOT NULL DEFAULT '执行中',
    template_type TEXT NOT NULL DEFAULT 'new',
    discount_price REAL,
    tax_rate REAL NOT NULL DEFAULT 0.06,
    months_json TEXT NOT NULL,
    created_at TEXT NOT NULL,
    updated_at TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS sections (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    contract_id INTEGER NOT NULL REFERENCES contracts(id) ON DELETE CASCADE,
    section_type TEXT NOT NULL DEFAULT 'assay',
    title TEXT NOT NULL DEFAULT '',
    matrix_type TEXT NOT NULL DEFAULT '',
    col_a_header TEXT NOT NULL DEFAULT '工作内容',
    col_b_header TEXT NOT NULL DEFAULT '未税单价              （个/元；mL/元）',
    col_c_header TEXT NOT NULL DEFAULT '数量',
    sort_order INTEGER NOT NULL DEFAULT 0
);

CREATE TABLE IF NOT EXISTS line_items (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    section_id INTEGER NOT NULL REFERENCES sections(id) ON DELETE CASCADE,
    name TEXT NOT NULL DEFAULT '',
    fee_type TEXT NOT NULL DEFAULT 'service',
    pricing_mode TEXT NOT NULL DEFAULT 'unit',
    unit_price REAL NOT NULL DEFAULT 0.0,
    quantity REAL NOT NULL DEFAULT 0.0,
    direct_untaxed_total REAL NOT NULL DEFAULT 0.0,
    direct_tax_unit_price REAL NOT NULL DEFAULT 0.0,
    remark TEXT NOT NULL DEFAULT '',
    topic_no TEXT NOT NULL DEFAULT '',
    sort_order INTEGER NOT NULL DEFAULT 0
);

CREATE TABLE IF NOT EXISTS subtotal_groups (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    contract_id INTEGER NOT NULL REFERENCES contracts(id) ON DELETE CASCADE,
    name TEXT NOT NULL,
    after_ym TEXT NOT NULL DEFAULT '',
    months_json TEXT NOT NULL,
    sort_order INTEGER NOT NULL DEFAULT 0
);

CREATE TABLE IF NOT EXISTS monthly_entries (
    line_item_id INTEGER NOT NULL REFERENCES line_items(id) ON DELETE CASCADE,
    ym TEXT NOT NULL,
    data_value REAL NOT NULL DEFAULT 0.0,
    revenue_override REAL,
    PRIMARY KEY (line_item_id, ym)
);

CREATE TABLE IF NOT EXISTS section_month_flags (
    section_id INTEGER NOT NULL REFERENCES sections(id) ON DELETE CASCADE,
    ym TEXT NOT NULL,
    status_text TEXT NOT NULL DEFAULT '',
    PRIMARY KEY (section_id, ym)
);

CREATE INDEX IF NOT EXISTS idx_contracts_wb ON contracts(workbook_id, sort_order);
CREATE INDEX IF NOT EXISTS idx_sections_contract ON sections(contract_id, sort_order);
CREATE INDEX IF NOT EXISTS idx_items_section ON line_items(section_id, sort_order);
CREATE INDEX IF NOT EXISTS idx_subtotals_contract ON subtotal_groups(contract_id, sort_order);
"""


def _now() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


class Database:
    def __init__(self, db_path: Path):
        self.db_path = Path(db_path)
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self.conn = sqlite3.connect(str(self.db_path), timeout=30.0)
        self.conn.row_factory = sqlite3.Row
        self.conn.execute("PRAGMA journal_mode = WAL;")
        self.conn.execute("PRAGMA foreign_keys = ON;")
        self.conn.executescript(SCHEMA_SQL)
        self._migrate_schema()
        self.conn.commit()

    def _migrate_schema(self) -> None:
        """Non-destructive online migration for existing SQLite databases."""
        c_cols = {
            r["name"] for r in self.conn.execute("PRAGMA table_info(contracts)").fetchall()
        }
        if "status" not in c_cols:
            self.conn.execute("ALTER TABLE contracts ADD COLUMN status TEXT NOT NULL DEFAULT '执行中'")
            for row in self.conn.execute("SELECT id, sheet_name FROM contracts").fetchall():
                inferred = infer_contract_status(row["sheet_name"])
                if inferred != "执行中":
                    self.conn.execute(
                        "UPDATE contracts SET status=? WHERE id=?", (inferred, row["id"])
                    )
        if "template_type" not in c_cols:
            self.conn.execute(
                "ALTER TABLE contracts ADD COLUMN template_type TEXT NOT NULL DEFAULT 'new'"
            )

        li_cols = {
            r["name"] for r in self.conn.execute("PRAGMA table_info(line_items)").fetchall()
        }
        if "direct_tax_unit_price" not in li_cols:
            self.conn.execute(
                "ALTER TABLE line_items ADD COLUMN direct_tax_unit_price REAL NOT NULL DEFAULT 0.0"
            )

        me_cols = {
            r["name"] for r in self.conn.execute("PRAGMA table_info(monthly_entries)").fetchall()
        }
        if "revenue_override" not in me_cols:
            self.conn.execute("ALTER TABLE monthly_entries ADD COLUMN revenue_override REAL")

        # Normalize any legacy multi-line client_name into single-line comma-separated
        for row in self.conn.execute(
            "SELECT id, client_name FROM contracts WHERE client_name LIKE '%' || char(10) || '%' OR client_name LIKE '%' || char(13) || '%'"
        ).fetchall():
            cleaned = normalize_client_name(row["client_name"])
            if cleaned != row["client_name"]:
                self.conn.execute(
                    "UPDATE contracts SET client_name=? WHERE id=?", (cleaned, row["id"])
                )

    def close(self) -> None:
        self.conn.close()

    def backup_to(self, dest_path: Path) -> None:
        dest = sqlite3.connect(str(dest_path))
        try:
            self.conn.backup(dest)
        finally:
            dest.close()

    def restore_from(self, src_path: Path) -> None:
        src = sqlite3.connect(str(src_path))
        try:
            src.backup(self.conn)
            self.conn.execute("PRAGMA foreign_keys = ON;")
            self._migrate_schema()
            self.conn.commit()
        finally:
            src.close()

    # ---- Workbooks ----

    def list_workbooks(self) -> list[Workbook]:
        rows = self.conn.execute(
            "SELECT * FROM workbooks ORDER BY id ASC"
        ).fetchall()
        return [
            Workbook(
                id=r["id"],
                name=r["name"],
                source_file=r["source_file"],
                notes=r["notes"],
                created_at=r["created_at"],
                updated_at=r["updated_at"],
            )
            for r in rows
        ]

    def create_workbook(self, name: str, source_file: str = "", notes: str = "") -> int:
        now = _now()
        cur = self.conn.execute(
            "INSERT INTO workbooks(name, source_file, notes, created_at, updated_at) VALUES (?, ?, ?, ?, ?)",
            (name, source_file, notes, now, now),
        )
        self.conn.commit()
        return int(cur.lastrowid)

    def rename_workbook(self, workbook_id: int, name: str) -> None:
        self.conn.execute(
            "UPDATE workbooks SET name=?, updated_at=? WHERE id=?",
            (name, _now(), workbook_id),
        )
        self.conn.commit()

    def delete_workbook(self, workbook_id: int) -> None:
        self.conn.execute("DELETE FROM workbooks WHERE id=?", (workbook_id,))
        self.conn.commit()

    # ---- Contracts (Sheets) ----

    def list_contracts(self, workbook_id: Optional[int] = None) -> list[Contract]:
        if workbook_id is not None:
            rows = self.conn.execute(
                "SELECT * FROM contracts WHERE workbook_id=? ORDER BY sort_order ASC, id ASC",
                (workbook_id,),
            ).fetchall()
        else:
            rows = self.conn.execute(
                "SELECT * FROM contracts ORDER BY workbook_id ASC, sort_order ASC, id ASC"
            ).fetchall()
        return [self._row_to_contract_summary(r) for r in rows]

    def _row_to_contract_summary(self, r: sqlite3.Row) -> Contract:
        return Contract(
            id=r["id"],
            workbook_id=r["workbook_id"],
            sheet_name=r["sheet_name"],
            sort_order=r["sort_order"],
            client_name=r["client_name"],
            contract_no=r["contract_no"],
            is_package=bool(r["is_package"]),
            pm_name=r["pm_name"],
            project_name=r["project_name"],
            status=r["status"] if "status" in r.keys() else "执行中",
            template_type=r["template_type"] if "template_type" in r.keys() else "new",
            discount_price=r["discount_price"],
            tax_rate=r["tax_rate"],
            months=json.loads(r["months_json"]),
        )

    def get_contract(self, contract_id: int) -> Optional[Contract]:
        row = self.conn.execute(
            "SELECT * FROM contracts WHERE id=?", (contract_id,)
        ).fetchone()
        if not row:
            return None
        contract = self._row_to_contract_summary(row)

        # Subtotal groups
        sg_rows = self.conn.execute(
            "SELECT * FROM subtotal_groups WHERE contract_id=? ORDER BY sort_order ASC, id ASC",
            (contract_id,),
        ).fetchall()
        contract.subtotal_groups = [
            SubtotalGroup(
                id=r["id"],
                contract_id=r["contract_id"],
                name=r["name"],
                after_ym=r["after_ym"],
                months=json.loads(r["months_json"]),
                sort_order=r["sort_order"],
            )
            for r in sg_rows
        ]

        # Sections
        sec_rows = self.conn.execute(
            "SELECT * FROM sections WHERE contract_id=? ORDER BY sort_order ASC, id ASC",
            (contract_id,),
        ).fetchall()

        sec_ids = [r["id"] for r in sec_rows]
        flags_by_sec: dict[int, dict[str, str]] = {sid: {} for sid in sec_ids}
        items_by_sec: dict[int, list[LineItem]] = {sid: [] for sid in sec_ids}

        if sec_ids:
            ph = ",".join("?" for _ in sec_ids)
            for fr in self.conn.execute(
                f"SELECT section_id, ym, status_text FROM section_month_flags WHERE section_id IN ({ph})",
                sec_ids,
            ).fetchall():
                flags_by_sec[fr["section_id"]][fr["ym"]] = fr["status_text"]

            item_rows = self.conn.execute(
                f"SELECT * FROM line_items WHERE section_id IN ({ph}) ORDER BY sort_order ASC, id ASC",
                sec_ids,
            ).fetchall()
            item_ids = [ir["id"] for ir in item_rows]
            monthly_by_item: dict[int, dict[str, float]] = {iid: {} for iid in item_ids}
            overrides_by_item: dict[int, dict[str, float]] = {iid: {} for iid in item_ids}
            if item_ids:
                iph = ",".join("?" for _ in item_ids)
                for mr in self.conn.execute(
                    f"SELECT line_item_id, ym, data_value, revenue_override FROM monthly_entries WHERE line_item_id IN ({iph})",
                    item_ids,
                ).fetchall():
                    if mr["data_value"] is not None and mr["data_value"] != 0.0:
                        monthly_by_item[mr["line_item_id"]][mr["ym"]] = mr["data_value"]
                    if mr["revenue_override"] is not None:
                        overrides_by_item[mr["line_item_id"]][mr["ym"]] = mr["revenue_override"]

            for ir in item_rows:
                items_by_sec[ir["section_id"]].append(
                    LineItem(
                        id=ir["id"],
                        section_id=ir["section_id"],
                        name=ir["name"],
                        fee_type=ir["fee_type"],
                        pricing_mode=ir["pricing_mode"],
                        unit_price=ir["unit_price"],
                        quantity=ir["quantity"],
                        direct_untaxed_total=ir["direct_untaxed_total"],
                        direct_tax_unit_price=ir["direct_tax_unit_price"] if "direct_tax_unit_price" in ir.keys() else 0.0,
                        remark=ir["remark"],
                        topic_no=ir["topic_no"],
                        sort_order=ir["sort_order"],
                        monthly_data=monthly_by_item.get(ir["id"], {}),
                        monthly_revenue_overrides=overrides_by_item.get(ir["id"], {}),
                    )
                )

        contract.sections = [
            Section(
                id=sr["id"],
                contract_id=sr["contract_id"],
                section_type=sr["section_type"],
                title=sr["title"],
                matrix_type=sr["matrix_type"],
                col_a_header=sr["col_a_header"],
                col_b_header=sr["col_b_header"],
                col_c_header=sr["col_c_header"],
                sort_order=sr["sort_order"],
                items=items_by_sec.get(sr["id"], []),
                month_flags=flags_by_sec.get(sr["id"], {}),
            )
            for sr in sec_rows
        ]
        return contract

    def save_full_contract(self, contract: Contract) -> int:
        """Insert a brand-new Contract with all sections, items, subtotal groups, and monthly data."""
        now = _now()
        with self.conn:
            max_order = self.conn.execute(
                "SELECT COALESCE(MAX(sort_order), -1) FROM contracts WHERE workbook_id=?",
                (contract.workbook_id,),
            ).fetchone()[0]
            sort_order = contract.sort_order if contract.sort_order > 0 else max_order + 1
            cur = self.conn.execute(
                """
                INSERT INTO contracts(
                    workbook_id, sheet_name, sort_order, client_name, contract_no,
                    is_package, pm_name, project_name, status, template_type, discount_price, tax_rate,
                    months_json, created_at, updated_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    contract.workbook_id,
                    contract.sheet_name,
                    sort_order,
                    normalize_client_name(contract.client_name),
                    contract.contract_no,
                    1 if contract.is_package else 0,
                    contract.pm_name,
                    contract.project_name,
                    contract.status or "执行中",
                    contract.template_type or "new",
                    contract.discount_price,
                    contract.tax_rate,
                    json.dumps(contract.months, ensure_ascii=False),
                    now,
                    now,
                ),
            )
            cid = int(cur.lastrowid)

            for idx, sg in enumerate(contract.subtotal_groups):
                self.conn.execute(
                    """
                    INSERT INTO subtotal_groups(contract_id, name, after_ym, months_json, sort_order)
                    VALUES (?, ?, ?, ?, ?)
                    """,
                    (cid, sg.name, sg.after_ym, json.dumps(sg.months, ensure_ascii=False), idx),
                )

            for s_idx, sec in enumerate(contract.sections):
                scur = self.conn.execute(
                    """
                    INSERT INTO sections(
                        contract_id, section_type, title, matrix_type,
                        col_a_header, col_b_header, col_c_header, sort_order
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        cid,
                        sec.section_type,
                        sec.title,
                        sec.matrix_type,
                        sec.col_a_header,
                        sec.col_b_header,
                        sec.col_c_header,
                        s_idx,
                    ),
                )
                sid = int(scur.lastrowid)

                for ym, flag in sec.month_flags.items():
                    if flag:
                        self.conn.execute(
                            "INSERT OR REPLACE INTO section_month_flags(section_id, ym, status_text) VALUES (?, ?, ?)",
                            (sid, ym, flag),
                        )

                for i_idx, item in enumerate(sec.items):
                    icur = self.conn.execute(
                        """
                        INSERT INTO line_items(
                            section_id, name, fee_type, pricing_mode,
                            unit_price, quantity, direct_untaxed_total,
                            direct_tax_unit_price, remark, topic_no, sort_order
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                        """,
                        (
                            sid,
                            item.name,
                            item.fee_type,
                            item.pricing_mode,
                            item.unit_price,
                            item.quantity,
                            item.direct_untaxed_total,
                            item.direct_tax_unit_price,
                            item.remark,
                            item.topic_no,
                            i_idx,
                        ),
                    )
                    iid = int(icur.lastrowid)
                    all_yms = set(item.monthly_data.keys()) | set(item.monthly_revenue_overrides.keys())
                    for ym in all_yms:
                        val = float(item.monthly_data.get(ym, 0.0) or 0.0)
                        ovr = item.monthly_revenue_overrides.get(ym)
                        if val != 0.0 or ovr is not None:
                            self.conn.execute(
                                "INSERT OR REPLACE INTO monthly_entries(line_item_id, ym, data_value, revenue_override) VALUES (?, ?, ?, ?)",
                                (iid, ym, val, float(ovr) if ovr is not None else None),
                            )
        return cid

    def update_contract_header(self, contract: Contract) -> None:
        self.conn.execute(
            """
            UPDATE contracts SET
                sheet_name=?, client_name=?, contract_no=?, is_package=?,
                pm_name=?, project_name=?, status=?, template_type=?, discount_price=?, tax_rate=?, updated_at=?
            WHERE id=?
            """,
            (
                contract.sheet_name,
                normalize_client_name(contract.client_name),
                contract.contract_no,
                1 if contract.is_package else 0,
                contract.pm_name,
                contract.project_name,
                contract.status or "执行中",
                contract.template_type or "new",
                contract.discount_price,
                contract.tax_rate,
                _now(),
                contract.id,
            ),
        )
        self.conn.commit()

    def replace_contract_snapshot(self, contract: Contract) -> None:
        """Atomically restore a full Contract snapshot in SQLite (used by Undo/Redo)."""
        now = _now()
        with self.conn:
            self.conn.execute(
                """
                UPDATE contracts SET
                    sheet_name=?, sort_order=?, client_name=?, contract_no=?,
                    is_package=?, pm_name=?, project_name=?, status=?, template_type=?, discount_price=?,
                    tax_rate=?, months_json=?, updated_at=?
                WHERE id=?
                """,
                (
                    contract.sheet_name,
                    contract.sort_order,
                    normalize_client_name(contract.client_name),
                    contract.contract_no,
                    1 if contract.is_package else 0,
                    contract.pm_name,
                    contract.project_name,
                    contract.status or "执行中",
                    contract.template_type or "new",
                    contract.discount_price,
                    contract.tax_rate,
                    json.dumps(contract.months, ensure_ascii=False),
                    now,
                    contract.id,
                ),
            )
            self.conn.execute("DELETE FROM subtotal_groups WHERE contract_id=?", (contract.id,))
            self.conn.execute("DELETE FROM sections WHERE contract_id=?", (contract.id,))

            for idx, sg in enumerate(contract.subtotal_groups):
                if sg.id > 0:
                    self.conn.execute(
                        """
                        INSERT INTO subtotal_groups(id, contract_id, name, after_ym, months_json, sort_order)
                        VALUES (?, ?, ?, ?, ?, ?)
                        """,
                        (
                            sg.id,
                            contract.id,
                            sg.name,
                            sg.after_ym,
                            json.dumps(sg.months, ensure_ascii=False),
                            idx,
                        ),
                    )
                else:
                    self.conn.execute(
                        """
                        INSERT INTO subtotal_groups(contract_id, name, after_ym, months_json, sort_order)
                        VALUES (?, ?, ?, ?, ?)
                        """,
                        (
                            contract.id,
                            sg.name,
                            sg.after_ym,
                            json.dumps(sg.months, ensure_ascii=False),
                            idx,
                        ),
                    )

            for s_idx, sec in enumerate(contract.sections):
                if sec.id > 0:
                    self.conn.execute(
                        """
                        INSERT INTO sections(
                            id, contract_id, section_type, title, matrix_type,
                            col_a_header, col_b_header, col_c_header, sort_order
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                        """,
                        (
                            sec.id,
                            contract.id,
                            sec.section_type,
                            sec.title,
                            sec.matrix_type,
                            sec.col_a_header,
                            sec.col_b_header,
                            sec.col_c_header,
                            s_idx,
                        ),
                    )
                    sid = sec.id
                else:
                    scur = self.conn.execute(
                        """
                        INSERT INTO sections(
                            contract_id, section_type, title, matrix_type,
                            col_a_header, col_b_header, col_c_header, sort_order
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                        """,
                        (
                            contract.id,
                            sec.section_type,
                            sec.title,
                            sec.matrix_type,
                            sec.col_a_header,
                            sec.col_b_header,
                            sec.col_c_header,
                            s_idx,
                        ),
                    )
                    sid = int(scur.lastrowid)

                for ym, flag in sec.month_flags.items():
                    if flag:
                        self.conn.execute(
                            "INSERT OR REPLACE INTO section_month_flags(section_id, ym, status_text) VALUES (?, ?, ?)",
                            (sid, ym, flag),
                        )

                for i_idx, item in enumerate(sec.items):
                    if item.id > 0:
                        self.conn.execute(
                            """
                            INSERT INTO line_items(
                                id, section_id, name, fee_type, pricing_mode,
                                unit_price, quantity, direct_untaxed_total,
                                direct_tax_unit_price, remark, topic_no, sort_order
                            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                            """,
                            (
                                item.id,
                                sid,
                                item.name,
                                item.fee_type,
                                item.pricing_mode,
                                item.unit_price,
                                item.quantity,
                                item.direct_untaxed_total,
                                item.direct_tax_unit_price,
                                item.remark,
                                item.topic_no,
                                i_idx,
                            ),
                        )
                        iid = item.id
                    else:
                        icur = self.conn.execute(
                            """
                            INSERT INTO line_items(
                                section_id, name, fee_type, pricing_mode,
                                unit_price, quantity, direct_untaxed_total,
                                direct_tax_unit_price, remark, topic_no, sort_order
                            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                            """,
                            (
                                sid,
                                item.name,
                                item.fee_type,
                                item.pricing_mode,
                                item.unit_price,
                                item.quantity,
                                item.direct_untaxed_total,
                                item.direct_tax_unit_price,
                                item.remark,
                                item.topic_no,
                                i_idx,
                            ),
                        )
                        iid = int(icur.lastrowid)

                    all_yms = set(item.monthly_data.keys()) | set(item.monthly_revenue_overrides.keys())
                    for ym in all_yms:
                        val = float(item.monthly_data.get(ym, 0.0) or 0.0)
                        ovr = item.monthly_revenue_overrides.get(ym)
                        if val != 0.0 or ovr is not None:
                            self.conn.execute(
                                "INSERT OR REPLACE INTO monthly_entries(line_item_id, ym, data_value, revenue_override) VALUES (?, ?, ?, ?)",
                                (iid, ym, val, float(ovr) if ovr is not None else None),
                            )

    def update_contract_timeline(
        self, contract_id: int, months: list[str], subtotal_groups: list[SubtotalGroup]
    ) -> None:
        with self.conn:
            self.conn.execute(
                "UPDATE contracts SET months_json=?, updated_at=? WHERE id=?",
                (json.dumps(months, ensure_ascii=False), _now(), contract_id),
            )
            self.conn.execute(
                "DELETE FROM subtotal_groups WHERE contract_id=?", (contract_id,)
            )
            for idx, sg in enumerate(subtotal_groups):
                self.conn.execute(
                    """
                    INSERT INTO subtotal_groups(contract_id, name, after_ym, months_json, sort_order)
                    VALUES (?, ?, ?, ?, ?)
                    """,
                    (
                        contract_id,
                        sg.name,
                        sg.after_ym,
                        json.dumps(sg.months, ensure_ascii=False),
                        idx,
                    ),
                )

    def delete_contract(self, contract_id: int) -> None:
        self.conn.execute("DELETE FROM contracts WHERE id=?", (contract_id,))
        self.conn.commit()

    def duplicate_contract(self, contract_id: int, new_sheet_name: str) -> int:
        c = self.get_contract(contract_id)
        if not c:
            raise ValueError("Contract not found")
        c.id = 0
        c.sheet_name = new_sheet_name
        c.sort_order = 0
        return self.save_full_contract(c)

    # ---- Sections ----

    def add_section(self, sec: Section) -> int:
        max_order = self.conn.execute(
            "SELECT COALESCE(MAX(sort_order), -1) FROM sections WHERE contract_id=?",
            (sec.contract_id,),
        ).fetchone()[0]
        cur = self.conn.execute(
            """
            INSERT INTO sections(
                contract_id, section_type, title, matrix_type,
                col_a_header, col_b_header, col_c_header, sort_order
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                sec.contract_id,
                sec.section_type,
                sec.title,
                sec.matrix_type,
                sec.col_a_header,
                sec.col_b_header,
                sec.col_c_header,
                max_order + 1,
            ),
        )
        self.conn.commit()
        return int(cur.lastrowid)

    def update_section(self, sec: Section) -> None:
        self.conn.execute(
            """
            UPDATE sections SET
                section_type=?, title=?, matrix_type=?,
                col_a_header=?, col_b_header=?, col_c_header=?
            WHERE id=?
            """,
            (
                sec.section_type,
                sec.title,
                sec.matrix_type,
                sec.col_a_header,
                sec.col_b_header,
                sec.col_c_header,
                sec.id,
            ),
        )
        self.conn.commit()

    def delete_section(self, section_id: int) -> None:
        self.conn.execute("DELETE FROM sections WHERE id=?", (section_id,))
        self.conn.commit()

    def move_section(self, contract_id: int, section_id: int, direction: int) -> None:
        rows = self.conn.execute(
            "SELECT id FROM sections WHERE contract_id=? ORDER BY sort_order ASC, id ASC",
            (contract_id,),
        ).fetchall()
        ids = [r["id"] for r in rows]
        if section_id not in ids:
            return
        idx = ids.index(section_id)
        new_idx = idx + direction
        if 0 <= new_idx < len(ids):
            ids[idx], ids[new_idx] = ids[new_idx], ids[idx]
            with self.conn:
                for order, sid in enumerate(ids):
                    self.conn.execute("UPDATE sections SET sort_order=? WHERE id=?", (order, sid))

    # ---- Line Items ----

    def add_line_item(self, item: LineItem) -> int:
        max_order = self.conn.execute(
            "SELECT COALESCE(MAX(sort_order), -1) FROM line_items WHERE section_id=?",
            (item.section_id,),
        ).fetchone()[0]
        cur = self.conn.execute(
            """
            INSERT INTO line_items(
                section_id, name, fee_type, pricing_mode,
                unit_price, quantity, direct_untaxed_total,
                direct_tax_unit_price, remark, topic_no, sort_order
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                item.section_id,
                item.name,
                item.fee_type,
                item.pricing_mode,
                item.unit_price,
                item.quantity,
                item.direct_untaxed_total,
                item.direct_tax_unit_price,
                item.remark,
                item.topic_no,
                max_order + 1,
            ),
        )
        self.conn.commit()
        return int(cur.lastrowid)

    def update_line_item(self, item: LineItem) -> None:
        self.conn.execute(
            """
            UPDATE line_items SET
                name=?, fee_type=?, pricing_mode=?, unit_price=?, quantity=?,
                direct_untaxed_total=?, direct_tax_unit_price=?, remark=?, topic_no=?
            WHERE id=?
            """,
            (
                item.name,
                item.fee_type,
                item.pricing_mode,
                item.unit_price,
                item.quantity,
                item.direct_untaxed_total,
                item.direct_tax_unit_price,
                item.remark,
                item.topic_no,
                item.id,
            ),
        )
        self.conn.commit()

    def delete_line_item(self, item_id: int) -> None:
        self.conn.execute("DELETE FROM line_items WHERE id=?", (item_id,))
        self.conn.commit()

    # ---- Monthly Data & Flags ----

    def set_monthly_entry(
        self,
        line_item_id: int,
        ym: str,
        data_value: float,
        revenue_override: Optional[float] = None,
        preserve_override: bool = False,
    ) -> None:
        if preserve_override:
            row = self.conn.execute(
                "SELECT revenue_override FROM monthly_entries WHERE line_item_id=? AND ym=?",
                (line_item_id, ym),
            ).fetchone()
            revenue_override = row["revenue_override"] if row else None

        if data_value == 0 and revenue_override is None:
            self.conn.execute(
                "DELETE FROM monthly_entries WHERE line_item_id=? AND ym=?",
                (line_item_id, ym),
            )
        else:
            self.conn.execute(
                "INSERT OR REPLACE INTO monthly_entries(line_item_id, ym, data_value, revenue_override) VALUES (?, ?, ?, ?)",
                (
                    line_item_id,
                    ym,
                    float(data_value),
                    float(revenue_override) if revenue_override is not None else None,
                ),
            )
        self.conn.commit()

    def set_monthly_revenue_override(
        self, line_item_id: int, ym: str, revenue_override: Optional[float]
    ) -> None:
        row = self.conn.execute(
            "SELECT data_value FROM monthly_entries WHERE line_item_id=? AND ym=?",
            (line_item_id, ym),
        ).fetchone()
        data_value = float(row["data_value"]) if row and row["data_value"] is not None else 0.0
        self.set_monthly_entry(line_item_id, ym, data_value, revenue_override=revenue_override)

    def set_section_month_flag(self, section_id: int, ym: str, status_text: str) -> None:
        if not status_text:
            self.conn.execute(
                "DELETE FROM section_month_flags WHERE section_id=? AND ym=?",
                (section_id, ym),
            )
        else:
            self.conn.execute(
                "INSERT OR REPLACE INTO section_month_flags(section_id, ym, status_text) VALUES (?, ?, ?)",
                (section_id, ym, status_text),
            )
        self.conn.commit()

    # ---- Template Contract Helper ----

    def create_blank_template_contract(self, workbook_id: int, sheet_name: str) -> int:
        """Create a new contract pre-populated with the standard 5-section CRO template."""
        months = list(DEFAULT_MONTHS)
        default_groups = [
            SubtotalGroup(0, 0, "合计", "2025-05", ["2025-03", "2025-04", "2025-05"], 0),
            SubtotalGroup(
                0,
                0,
                "2026年收入 合计",
                "2026-12",
                [m for m in months if m.startswith("2026-")],
                1,
            ),
        ]
        sections = [
            Section(
                id=0,
                contract_id=0,
                section_type="assay",
                title="PK(血药浓度)/LC-MS/MS",
                matrix_type="血浆",
                col_a_header="工作内容",
                col_b_header="未税单价              （个/元；mL/元）",
                col_c_header="数量",
                items=[
                    LineItem(0, 0, "方法开发", "service", "unit", 60000, 0),
                    LineItem(0, 0, "方法验证", "service", "unit", 120000, 0),
                    LineItem(0, 0, "样本分析", "service", "unit", 260, 0),
                    LineItem(0, 0, "ISR", "service", "unit", 260, 0),
                    LineItem(0, 0, "样本分析报告", "service", "unit", 10000, 0),
                    LineItem(0, 0, "长期稳定性", "service", "unit", 10000, 0),
                    LineItem(0, 0, "样本分析-空白基质", "non_service", "unit", 50, 0),
                ],
            ),
            Section(
                id=0,
                contract_id=0,
                section_type="blood_kit",
                title="采血包&手册",
                col_a_header="试剂/耗材名称*每样本使用数量",
                col_b_header="未税单价（元/个）",
                col_c_header="样本数量",
                items=[
                    LineItem(0, 0, "采血包运输费", "non_service", "unit", 100, 0),
                    LineItem(0, 0, "国内冷链运输服务", "non_service", "unit", 2000, 0),
                ],
            ),
            Section(
                id=0,
                contract_id=0,
                section_type="reagent",
                title="试剂&耗材",
                col_a_header="工作内容",
                col_b_header="未税单价（元）",
                col_c_header="数量",
                items=[
                    LineItem(0, 0, "PK(血药浓度)/LC-MS/MS", "non_service", "actual", 0, 0),
                    LineItem(0, 0, "试剂代采人工服务费(10%)", "non_service", "lump_sum", 0, 0, 0),
                ],
            ),
            Section(
                id=0,
                contract_id=0,
                section_type="other",
                title="其他费用",
                col_a_header="项目",
                col_b_header="单价（元）",
                col_c_header="数量",
                items=[
                    LineItem(0, 0, "参数计算", "service", "unit", 10000, 0),
                    LineItem(0, 0, "样品储存(-70℃)", "non_service", "unit", 1, 0),
                ],
            ),
        ]
        contract = Contract(
            id=0,
            workbook_id=workbook_id,
            sheet_name=sheet_name,
            months=months,
            subtotal_groups=default_groups,
            sections=sections,
        )
        return self.save_full_contract(contract)
