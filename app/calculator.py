"""Pure calculation engine with exact Excel ROUND(..., 2) parity."""
from __future__ import annotations

from dataclasses import dataclass
from decimal import Decimal, ROUND_HALF_UP
from typing import Optional

from app.models import (
    ComputedContract,
    ComputedItem,
    ComputedSection,
    Contract,
    SubtotalGroup,
)

TWO_PLACES = Decimal("0.01")


def to_dec(val: float | int | str | Decimal | None) -> Decimal:
    if val is None or val == "":
        return Decimal("0")
    if isinstance(val, Decimal):
        return val
    return Decimal(str(val))


def r2(val: Decimal | float | int) -> Decimal:
    """Round half up to 2 decimal places, matching Excel ROUND(x, 2)."""
    return to_dec(val).quantize(TWO_PLACES, rounding=ROUND_HALF_UP)


def f2(val: Decimal | float | int) -> float:
    return float(r2(val))


@dataclass
class TimelineSlot:
    """Represents either a month (Data + Revenue pair) or an inserted Subtotal column."""
    kind: str  # "month" | "subtotal"
    ym: str = ""
    group: Optional[SubtotalGroup] = None


def build_timeline_slots(
    months: list[str], subtotal_groups: list[SubtotalGroup]
) -> list[TimelineSlot]:
    """Build ordered horizontal layout of month pairs and grouped subtotal columns."""
    slots: list[TimelineSlot] = []
    ordered_groups = sorted(subtotal_groups, key=lambda g: (g.sort_order, g.id))
    placed_ids: set[int] = set()
    month_set = set(months)

    for ym in months:
        slots.append(TimelineSlot(kind="month", ym=ym))
        for g in ordered_groups:
            if g.after_ym == ym:
                slots.append(TimelineSlot(kind="subtotal", group=g))
                placed_ids.add(g.id)

    for g in ordered_groups:
        if g.id not in placed_ids and (not g.after_ym or g.after_ym not in month_set):
            slots.append(TimelineSlot(kind="subtotal", group=g))

    return slots


def compute_contract(contract: Contract) -> ComputedContract:
    """Compute all quotation totals, discount factor, monthly revenues (with cap & overrides), and subtotals.

    Supports both:
    - New template ('new'): per-section service/non-service rounding & ROUND(..., 2) at each step (F, G, H).
    - Old template ('old'): section-level total rounding & full-precision F/G chain matching legacy Excel formulas.
    """
    tax_rate = to_dec(contract.tax_rate)
    tax_mult = Decimal("1") + tax_rate
    is_old = (contract.template_type or "new") == "old"

    # Pass 1: Untaxed totals per item & section summaries
    item_untaxed: dict[int, Decimal] = {}
    sec_comp_map: dict[int, ComputedSection] = {}

    service_total_taxed = Decimal("0.00")
    non_service_total_taxed = Decimal("0.00")

    for sec in contract.sections:
        svc_untaxed = Decimal("0.00")
        nonsvc_untaxed = Decimal("0.00")
        for item in sec.items:
            if item.pricing_mode == "unit":
                u = r2(to_dec(item.unit_price) * to_dec(item.quantity))
            elif item.pricing_mode == "lump_sum":
                u = r2(to_dec(item.direct_untaxed_total))
            else:  # "actual" (据实结算) or "direct_tax_unit"
                u = Decimal("0.00")
            item_untaxed[item.id] = u
            if item.fee_type == "service":
                svc_untaxed = r2(svc_untaxed + u)
            else:
                nonsvc_untaxed = r2(nonsvc_untaxed + u)

        if is_old:
            # Old template sums the entire section untaxed total first, then computes 6% tax
            sec_untaxed = r2(svc_untaxed + nonsvc_untaxed)
            sec_tax = r2(sec_untaxed * tax_rate)
            if nonsvc_untaxed == Decimal("0.00"):
                svc_tax = sec_tax
                nonsvc_tax = Decimal("0.00")
            elif svc_untaxed == Decimal("0.00"):
                svc_tax = Decimal("0.00")
                nonsvc_tax = sec_tax
            else:
                svc_tax = r2(svc_untaxed * tax_rate)
                nonsvc_tax = r2(sec_tax - svc_tax)
            svc_taxed = r2(svc_untaxed + svc_tax)
            nonsvc_taxed = r2(nonsvc_untaxed + nonsvc_tax)
        else:
            svc_tax = r2(svc_untaxed * tax_rate)
            svc_taxed = r2(svc_untaxed + svc_tax)
            nonsvc_tax = r2(nonsvc_untaxed * tax_rate)
            nonsvc_taxed = r2(nonsvc_untaxed + nonsvc_tax)

        service_total_taxed = r2(service_total_taxed + svc_taxed)
        non_service_total_taxed = r2(non_service_total_taxed + nonsvc_taxed)

        sec_comp_map[sec.id] = ComputedSection(
            section_id=sec.id,
            service_untaxed=float(svc_untaxed),
            service_tax=float(svc_tax),
            service_taxed=float(svc_taxed),
            non_service_untaxed=float(nonsvc_untaxed),
            non_service_tax=float(nonsvc_tax),
            non_service_taxed=float(nonsvc_taxed),
        )

    final_contract_total = r2(service_total_taxed + non_service_total_taxed)
    if contract.discount_price is not None:
        discount_price = r2(to_dec(contract.discount_price))
    else:
        discount_price = final_contract_total

    if service_total_taxed == Decimal("0.00"):
        discount_rate = Decimal("1")
    else:
        discount_rate = (discount_price - non_service_total_taxed) / service_total_taxed

    # Pass 2: Discounted prices (F, G, H), monthly revenue (formula or direct total override), and subtotals
    contract_monthly_totals: dict[str, Decimal] = {ym: Decimal("0.00") for ym in contract.months}
    contract_subtotal_totals: dict[int, Decimal] = {g.id: Decimal("0.00") for g in contract.subtotal_groups}
    discounted_h_total = Decimal("0.00")
    total_recognized = Decimal("0.00")
    capped_recognized_total = Decimal("0.00")

    for sec in contract.sections:
        sec_comp = sec_comp_map[sec.id]
        sec_monthly_totals: dict[str, Decimal] = {ym: Decimal("0.00") for ym in contract.months}
        sec_subtotal_totals: dict[int, Decimal] = {g.id: Decimal("0.00") for g in contract.subtotal_groups}

        for item in sec.items:
            u = item_untaxed[item.id]
            f_val: Optional[Decimal] = None
            g_val: Optional[Decimal] = None
            g_calc: Optional[Decimal] = None  # Precision used for monthly formula multiplication
            h_val: Decimal = Decimal("0.00")

            if item.pricing_mode == "unit":
                up = to_dec(item.unit_price)
                qty = to_dec(item.quantity)
                if is_old:
                    # Legacy Excel formulas do not prematurely ROUND F and G before multiplying
                    f_raw = (up * discount_rate) if item.fee_type == "service" else up
                    g_raw = f_raw * tax_mult
                    f_val = r2(f_raw)
                    g_val = r2(g_raw)
                    g_calc = g_raw
                    h_val = r2(g_raw * qty)
                else:
                    if item.fee_type == "service":
                        f_val = r2(up * discount_rate)
                    else:
                        f_val = r2(up)
                    g_val = r2(f_val * tax_mult)
                    g_calc = g_val
                    h_val = r2(g_val * qty)
            elif item.pricing_mode == "direct_tax_unit":
                f_val = None
                g_val = r2(to_dec(item.direct_tax_unit_price))
                g_calc = to_dec(item.direct_tax_unit_price) if is_old else g_val
                h_val = Decimal("0.00")
            elif item.pricing_mode == "lump_sum":
                f_val = None
                g_val = None
                g_calc = None
                h_val = r2(u * tax_mult)
            else:
                f_val = None
                g_val = None
                g_calc = None
                h_val = Decimal("0.00")

            discounted_h_total = r2(discounted_h_total + h_val)
            apply_h_cap = contract.is_package and item.pricing_mode != "direct_tax_unit"

            # Monthly revenue recognition (supports direct total price override + negative reversal entries!)
            monthly_rev: dict[str, float] = {}
            monthly_capped: dict[str, bool] = {}
            monthly_overridden: dict[str, bool] = {}
            monthly_mismatch: dict[str, bool] = {}
            monthly_formula_rev: dict[str, float] = {}
            cumulative = Decimal("0.00")

            for ym in contract.months:
                data_val = to_dec(item.monthly_data.get(ym, 0.0))
                if g_calc is not None:
                    raw_rev = r2(data_val * g_calc)
                else:
                    raw_rev = Decimal("0.00")

                if apply_h_cap:
                    remaining_cap = max(Decimal("0.00"), r2(h_val - cumulative))
                    if raw_rev > remaining_cap and raw_rev > Decimal("0.00"):
                        formula_rev = remaining_cap
                        formula_capped = True
                    else:
                        formula_rev = raw_rev
                        formula_capped = False
                else:
                    formula_rev = raw_rev
                    formula_capped = False

                if ym in item.monthly_revenue_overrides:
                    rev = r2(to_dec(item.monthly_revenue_overrides[ym]))
                    capped = False
                    overridden = True
                    mismatch = abs(rev - formula_rev) >= Decimal("0.005")
                else:
                    rev = formula_rev
                    capped = formula_capped
                    overridden = False
                    mismatch = False

                cumulative = r2(cumulative + rev)
                monthly_rev[ym] = float(rev)
                monthly_capped[ym] = capped
                monthly_overridden[ym] = overridden
                monthly_mismatch[ym] = mismatch
                monthly_formula_rev[ym] = float(formula_rev)
                sec_monthly_totals[ym] = r2(sec_monthly_totals[ym] + rev)
                contract_monthly_totals[ym] = r2(contract_monthly_totals[ym] + rev)

            subtotal_vals: dict[int, float] = {}
            for g in contract.subtotal_groups:
                s_val = Decimal("0.00")
                for ym in g.months:
                    if ym in monthly_rev:
                        s_val = r2(s_val + to_dec(monthly_rev[ym]))
                subtotal_vals[g.id] = float(s_val)
                sec_subtotal_totals[g.id] = r2(sec_subtotal_totals[g.id] + s_val)
                contract_subtotal_totals[g.id] = r2(contract_subtotal_totals[g.id] + s_val)

            total_recognized = r2(total_recognized + cumulative)
            if apply_h_cap:
                capped_recognized_total = r2(capped_recognized_total + cumulative)
            remaining = float(r2(h_val - cumulative)) if apply_h_cap else None

            sec_comp.items[item.id] = ComputedItem(
                item_id=item.id,
                untaxed_total=float(u),
                discounted_unit_price=float(f_val) if f_val is not None else None,
                discounted_tax_unit_price=float(g_val) if g_val is not None else None,
                discounted_tax_total=float(h_val),
                monthly_revenue=monthly_rev,
                monthly_capped=monthly_capped,
                monthly_overridden=monthly_overridden,
                monthly_formula_mismatch=monthly_mismatch,
                monthly_formula_revenue=monthly_formula_rev,
                subtotal_values=subtotal_vals,
                total_recognized=float(cumulative),
                remaining_budget=remaining,
            )

        sec_comp.monthly_revenue_totals = {ym: float(v) for ym, v in sec_monthly_totals.items()}
        sec_comp.subtotal_totals = {gid: float(v) for gid, v in sec_subtotal_totals.items()}

    return ComputedContract(
        contract_id=contract.id,
        service_total_taxed=float(service_total_taxed),
        non_service_total_taxed=float(non_service_total_taxed),
        final_contract_total=float(final_contract_total),
        discount_price=float(discount_price),
        discount_rate=float(discount_rate),
        discounted_h_total=float(discounted_h_total),
        total_recognized=float(total_recognized),
        remaining_total=float(r2(discounted_h_total - capped_recognized_total)) if contract.is_package else None,
        monthly_totals={ym: float(v) for ym, v in contract_monthly_totals.items()},
        subtotal_totals={gid: float(v) for gid, v in contract_subtotal_totals.items()},
        sections=sec_comp_map,
    )
