"""Domain dataclasses for multi-workbook / multi-sheet contracts and computed metrics."""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Optional


SECTION_TYPE_LABELS = {
    "assay": "检测指标",
    "blood_kit": "采血包&手册",
    "reagent": "试剂&耗材",
    "other": "其他费用",
}

FEE_TYPE_LABELS = {
    "service": "服务费",
    "non_service": "非服务费",
}

TEMPLATE_TYPE_LABELS = {
    "new": "新模板",
    "old": "老模板",
}

PRICING_MODE_LABELS = {
    "unit": "单价×数量",
    "direct_tax_unit": "直接含税单价(G)",
    "lump_sum": "直接未税总价",
    "actual": "据实结算",
}

CONTRACT_STATUSES = [
    "执行中",
    "结算中",
    "已结算",
    "已回款",
    "已终止",
    "暂停",
    "暂未启动",
    "作废",
]


def infer_contract_status(sheet_name: str) -> str:
    """Infer initial contract status from sheet name keywords."""
    s = sheet_name or ""
    if "作废" in s:
        return "作废"
    if "终止" in s:
        return "已终止"
    if "回款" in s:
        return "已回款"
    if "已结算" in s or "已按合同" in s:
        return "已结算"
    if "结算中" in s:
        return "结算中"
    if "暂停" in s:
        return "暂停"
    if "未启动" in s or "未开展" in s:
        return "暂未启动"
    return "执行中"


def normalize_client_name(text: str) -> str:
    """Join multi-line client names into a single line separated by Chinese comma '，'."""
    if not text:
        return ""
    lines = [ln.strip().rstrip("，,") for ln in str(text).replace("\r\n", "\n").replace("\r", "\n").split("\n")]
    lines = [ln for ln in lines if ln]
    return "，".join(lines)

DEFAULT_MONTHS = [
    "2025-03", "2025-04", "2025-05", "2025-06", "2025-07",
    "2025-08", "2025-09", "2025-10", "2025-11", "2025-12",
    "2026-01", "2026-02", "2026-03", "2026-04", "2026-05",
    "2026-06", "2026-07", "2026-08", "2026-09", "2026-10",
    "2026-11", "2026-12",
]


@dataclass
class Workbook:
    id: int
    name: str
    source_file: str = ""
    notes: str = ""
    created_at: str = ""
    updated_at: str = ""


@dataclass
class SubtotalGroup:
    id: int
    contract_id: int
    name: str
    after_ym: str  # Placed immediately after this YYYY-MM column pair
    months: list[str] = field(default_factory=list)
    sort_order: int = 0


@dataclass
class LineItem:
    id: int
    section_id: int
    name: str
    fee_type: str = "service"  # "service" | "non_service"
    pricing_mode: str = "unit"  # "unit" | "direct_tax_unit" | "lump_sum" | "actual"
    unit_price: float = 0.0
    quantity: float = 0.0
    direct_untaxed_total: float = 0.0
    direct_tax_unit_price: float = 0.0  # Direct tax-inclusive unit price (G) for actual pass-through items (e.g. DCSJ)
    remark: str = ""
    topic_no: str = ""
    sort_order: int = 0
    monthly_data: dict[str, float] = field(default_factory=dict)  # YYYY-MM -> data value
    monthly_revenue_overrides: dict[str, float] = field(default_factory=dict)  # YYYY-MM -> direct total price override


@dataclass
class Section:
    id: int
    contract_id: int
    section_type: str = "assay"  # "assay" | "blood_kit" | "reagent" | "other"
    title: str = ""
    matrix_type: str = ""
    col_a_header: str = "工作内容"
    col_b_header: str = "未税单价              （个/元；mL/元）"
    col_c_header: str = "数量"
    sort_order: int = 0
    items: list[LineItem] = field(default_factory=list)
    month_flags: dict[str, str] = field(default_factory=dict)  # YYYY-MM -> status text


@dataclass
class Contract:
    id: int
    workbook_id: int
    sheet_name: str
    sort_order: int = 0
    client_name: str = ""
    contract_no: str = ""
    is_package: bool = False
    pm_name: str = ""
    project_name: str = ""
    status: str = "执行中"
    template_type: str = "new"  # "new" | "old"
    discount_price: Optional[float] = None  # None means no discount (equals final total)
    tax_rate: float = 0.06
    months: list[str] = field(default_factory=lambda: list(DEFAULT_MONTHS))
    subtotal_groups: list[SubtotalGroup] = field(default_factory=list)
    sections: list[Section] = field(default_factory=list)


# ---- Computed Results ----

@dataclass
class ComputedItem:
    item_id: int
    untaxed_total: float
    discounted_unit_price: Optional[float]
    discounted_tax_unit_price: Optional[float]
    discounted_tax_total: float
    monthly_revenue: dict[str, float] = field(default_factory=dict)
    monthly_capped: dict[str, bool] = field(default_factory=dict)
    monthly_overridden: dict[str, bool] = field(default_factory=dict)
    monthly_formula_mismatch: dict[str, bool] = field(default_factory=dict)
    monthly_formula_revenue: dict[str, float] = field(default_factory=dict)
    subtotal_values: dict[int, float] = field(default_factory=dict)
    total_recognized: float = 0.0
    remaining_budget: Optional[float] = None  # Only applicable to package contracts (打包合同)


@dataclass
class ComputedSection:
    section_id: int
    service_untaxed: float = 0.0
    service_tax: float = 0.0
    service_taxed: float = 0.0
    non_service_untaxed: float = 0.0
    non_service_tax: float = 0.0
    non_service_taxed: float = 0.0
    items: dict[int, ComputedItem] = field(default_factory=dict)
    monthly_revenue_totals: dict[str, float] = field(default_factory=dict)
    subtotal_totals: dict[int, float] = field(default_factory=dict)


@dataclass
class ComputedContract:
    contract_id: int
    service_total_taxed: float = 0.0
    non_service_total_taxed: float = 0.0
    final_contract_total: float = 0.0
    discount_price: float = 0.0
    discount_rate: float = 1.0
    discounted_h_total: float = 0.0
    total_recognized: float = 0.0
    remaining_total: Optional[float] = None  # Only applicable to package contracts (打包合同)
    monthly_totals: dict[str, float] = field(default_factory=dict)
    subtotal_totals: dict[int, float] = field(default_factory=dict)
    sections: dict[int, ComputedSection] = field(default_factory=dict)
