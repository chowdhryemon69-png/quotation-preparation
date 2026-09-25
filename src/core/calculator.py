"""
Centralized Calculation Engine for Procurement Estimates and Quotations (Milestone 2).

Core Architectural Tenet:
Single Source of Truth:
Procurement Item Schedule -> Quotation 1 Rates (Lowest / Base Quotation)
      │
      ├──────────────► Estimate Base Value = SUM(Quantity × Q1 Unit Rate)
      │
      ├──────────────► Quotation 2 Rates (Item rates adjusted by +3% to +10%)
      │
      └──────────────► Quotation 3 Rates (Item rates adjusted by +3% to +10%)

Consistent Monetary Rounding Rule:
For every item in an adjusted quotation (Q2, Q3):
1. Calculate adjusted item rate: raw_rate = Q1_Rate × (1 + adjustment% / 100)
2. Apply the project's monetary rounding policy: adjusted_rate = round_monetary(raw_rate)
3. Calculate line total: line_total = quantity × adjusted_rate
4. Sum line totals: total = SUM(line_totals)
5. Use the resulting sum as the quotation total.
"""

from decimal import Decimal, ROUND_HALF_UP
from typing import List, Union, Optional, Dict
from src.core.models import (
    ProcurementItem,
    EstimateSummary,
    QuotationItem,
    SupplierQuotation,
    QuotationComparisonItem,
    QuotationComparison,
    ThreeQuotationPackage,
)
from src.core.bangla_words import amount_to_bangla_words


# Centralized monetary rounding policy (standard half-up to whole Taka)
MONEY_EXPONENT = Decimal("1")
RATE_EXPONENT = Decimal("0.01")

# Permitted adjustment range for Quotation 2 and Quotation 3
MIN_ADJUSTMENT_PCT = Decimal("3.0")
MAX_ADJUSTMENT_PCT = Decimal("10.0")


def round_monetary(amount: Union[Decimal, float, int]) -> Decimal:
    """
    Centralized monetary rounding function.
    Rounds to whole Taka using ROUND_HALF_UP as established by the procurement samples.
    """
    dec = Decimal(str(amount))
    return dec.quantize(MONEY_EXPONENT, rounding=ROUND_HALF_UP)


def round_rate(rate: Union[Decimal, float, int]) -> Decimal:
    """Rounds a unit rate to 2 decimal places if fractional, or whole Taka if integer."""
    dec = Decimal(str(rate))
    if dec == dec.to_integral():
        return dec.quantize(MONEY_EXPONENT, rounding=ROUND_HALF_UP)
    return dec.quantize(RATE_EXPONENT, rounding=ROUND_HALF_UP)


def calculate_line_total(quantity: Union[Decimal, float, int], rate: Union[Decimal, float, int]) -> Decimal:
    """Calculate line item total = Quantity × Rate."""
    return Decimal(str(quantity)) * Decimal(str(rate))


def calculate_estimate_subtotal(items: List[ProcurementItem]) -> Decimal:
    """Calculate items subtotal = SUM(Quantity × Base Rate)."""
    total = sum(calculate_line_total(item.quantity, item.base_rate) for item in items)
    return round_monetary(total)


def calculate_profit(subtotal: Decimal, rate: Decimal = Decimal("0.10")) -> Decimal:
    """Contractor profit = subtotal × profit_rate."""
    return round_monetary(subtotal * rate)


def calculate_establishment_cost(subtotal: Decimal, rate: Decimal = Decimal("0.02")) -> Decimal:
    """Establishment cost = subtotal × establishment_rate."""
    return round_monetary(subtotal * rate)


def calculate_income_tax(subtotal: Decimal, rate: Decimal = Decimal("0.05")) -> Decimal:
    """Income tax / AIT = subtotal × income_tax_rate."""
    return round_monetary(subtotal * rate)


def calculate_combined_addition(
    subtotal: Decimal,
    profit_rate: Decimal = Decimal("0.10"),
    establishment_rate: Decimal = Decimal("0.02"),
    income_tax_rate: Decimal = Decimal("0.05"),
) -> Decimal:
    """
    Combined Addition = (Profit% + Establishment% + IncomeTax%) × Subtotal
    Default: (10% + 2% + 5%) = 17% of Subtotal.
    """
    total_rate = profit_rate + establishment_rate + income_tax_rate
    return round_monetary(subtotal * total_rate)


def calculate_gross_inclusive_vat(
    net_amount: Decimal,
    vat_rate: Decimal = Decimal("0.10"),
) -> tuple[Decimal, Decimal]:
    """
    Calculate statutory gross-inclusive VAT:
    Grand Total = round(net_amount / (1 - vat_rate))
    VAT = Grand Total - net_amount (which matches Grand Total × vat_rate)
    Returns: (grand_total, vat_amount)
    """
    divisor = Decimal("1") - vat_rate
    grand_total = round_monetary(net_amount / divisor)
    vat_amount = grand_total - net_amount
    return grand_total, vat_amount


def calculate_estimate(
    items: List[ProcurementItem],
    profit_rate: Decimal = Decimal("0.10"),
    establishment_rate: Decimal = Decimal("0.02"),
    income_tax_rate: Decimal = Decimal("0.05"),
    vat_rate: Decimal = Decimal("0.10"),
) -> EstimateSummary:
    """
    Calculate the full Estimate breakdown from procurement items.
    Reproduces the exact sample numbers (76,880 -> 13,070 -> 9,994 -> 99,944).
    """
    subtotal = calculate_estimate_subtotal(items)
    profit = calculate_profit(subtotal, profit_rate)
    establishment = calculate_establishment_cost(subtotal, establishment_rate)
    income_tax = calculate_income_tax(subtotal, income_tax_rate)

    combined_rate = profit_rate + establishment_rate + income_tax_rate
    combined_addition = calculate_combined_addition(subtotal, profit_rate, establishment_rate, income_tax_rate)

    net_before_vat = subtotal + combined_addition
    grand_total, vat_amount = calculate_gross_inclusive_vat(net_before_vat, vat_rate)

    in_words = amount_to_bangla_words(grand_total)

    return EstimateSummary(
        items=items,
        subtotal=subtotal,
        profit_rate=profit_rate,
        profit_amount=profit,
        establishment_rate=establishment_rate,
        establishment_amount=establishment,
        income_tax_rate=income_tax_rate,
        income_tax_amount=income_tax,
        combined_addition_rate=combined_rate,
        combined_addition_amount=combined_addition,
        net_before_vat=net_before_vat,
        vat_rate=vat_rate,
        vat_amount=vat_amount,
        grand_total=grand_total,
        amount_in_words=in_words,
    )


def calculate_estimate_from_quotation(
    quotation: SupplierQuotation,
    profit_rate: Decimal = Decimal("0.10"),
    establishment_rate: Decimal = Decimal("0.02"),
    income_tax_rate: Decimal = Decimal("0.05"),
    vat_rate: Decimal = Decimal("0.10"),
) -> EstimateSummary:
    """
    Calculate the official Estimate using Quotation 1 as the single source of truth.
    Base Value = SUM(Item Quantity × Quotation 1 Unit Rate).
    Then applies:
    - 10% Contractor Profit
    - 2% Establishment Cost
    - 5% Income Tax / AIT
    = 17% Combined Addition
    Net Before VAT = Base Value + 17%
    Grand Total = Net Before VAT / 0.90
    VAT = Grand Total - Net Before VAT
    """
    procurement_items = [
        ProcurementItem(
            serial_no=item.serial_no,
            description=item.description,
            quantity=item.quantity,
            unit=item.unit,
            base_rate=item.supplier_rate,
        )
        for item in quotation.items
    ]
    return calculate_estimate(
        procurement_items,
        profit_rate=profit_rate,
        establishment_rate=establishment_rate,
        income_tax_rate=income_tax_rate,
        vat_rate=vat_rate,
    )


def calculate_quotation_total(items: List[QuotationItem]) -> Decimal:
    """
    Quotation total = SUM(Supplier Unit Rates).
    Preserved for schedule rate totals.
    """
    total = sum(item.supplier_rate for item in items)
    return round_monetary(total)


def calculate_quotation_base_total(items: List[QuotationItem]) -> Decimal:
    """
    Quotation base total = SUM(Quantity × Supplier Unit Rate).
    This is the procurement contract value and the basis of the estimate.
    """
    total = sum(item.quantity * item.supplier_rate for item in items)
    return round_monetary(total)


def generate_adjusted_quotation(
    base_quotation: SupplierQuotation,
    adjustment_pct: Union[Decimal, float, int],
    supplier_id: str,
    supplier_name: str,
    template_filename: str,
    quotation_no: str = "",
    quotation_date: str = "",
    is_simulation: bool = False,
    validate_range: bool = True,
) -> SupplierQuotation:
    """
    Generate an adjusted supplier quotation (Quotation 2 or Quotation 3)
    derived from Quotation 1 by adjusting individual item rates.

    Follows the mandatory 5-step rounding rule:
    1. Calculate adjusted item rate: Q1_Rate × (1 + adjustment% / 100)
    2. Apply the project's monetary rounding policy: round_monetary(adjusted_rate)
    3. Calculate line total: quantity × adjusted_rate
    4. Sum line totals: base_total = SUM(line_totals)
    5. Use resulting sum as quotation total.

    Enforces that adjustment_pct is between 3.0% and 10.0%.
    """
    adj_dec = Decimal(str(adjustment_pct))
    if validate_range:
        if not (MIN_ADJUSTMENT_PCT <= adj_dec <= MAX_ADJUSTMENT_PCT):
            raise ValueError(
                f"Adjustment percentage must be between {MIN_ADJUSTMENT_PCT}% and {MAX_ADJUSTMENT_PCT}%. "
                f"Got: {adj_dec}%"
            )

    adj_factor = Decimal("1") + (adj_dec / Decimal("100"))
    adjusted_items = []

    for item in base_quotation.items:
        # Step 1 & 2: Calculate and round individual item rate
        adjusted_rate = round_monetary(item.supplier_rate * adj_factor)
        adjusted_items.append(
            QuotationItem(
                serial_no=item.serial_no,
                description=item.description,
                unit=item.unit,
                quantity=item.quantity,
                supplier_rate=adjusted_rate,
            )
        )

    # Step 3, 4, 5: Sum line totals for base_total, and sum rates for schedule_total
    base_total = calculate_quotation_base_total(adjusted_items)
    schedule_total = calculate_quotation_total(adjusted_items)

    in_words = amount_to_bangla_words(base_total)

    return SupplierQuotation(
        supplier_id=supplier_id,
        supplier_name=supplier_name,
        quotation_no=quotation_no or f"{supplier_id.upper()}-AUTO",
        quotation_date=quotation_date or base_quotation.quotation_date,
        template_filename=template_filename,
        items=adjusted_items,
        total_amount=base_total,
        schedule_total=schedule_total,
        adjustment_percentage=adj_dec,
        amount_in_words=in_words,
        is_simulation=is_simulation,
        simulation_label="SIMULATION / NOT AN ACTUAL SUPPLIER QUOTATION" if is_simulation else None,
    )


def simulate_quotation_rates(
    base_items: List[ProcurementItem],
    adjustment_pct: Union[Decimal, float, int],
    supplier_id: str,
    supplier_name: str,
    template_filename: str,
    quotation_no: str = "",
    quotation_date: str = "",
) -> SupplierQuotation:
    """
    Generate hypothetical rate scenarios for planning and simulation.
    Preserves backward compatibility while tagging output explicitly as SIMULATION.
    """
    adj_dec = Decimal(str(adjustment_pct))
    adj_factor = Decimal("1") + (adj_dec / Decimal("100"))
    quotation_items = []

    for item in base_items:
        simulated_rate = round_monetary(item.base_rate * adj_factor)
        quotation_items.append(
            QuotationItem(
                serial_no=item.serial_no,
                description=item.description,
                unit=item.unit,
                quantity=item.quantity,
                supplier_rate=simulated_rate,
            )
        )

    base_total = calculate_quotation_base_total(quotation_items)
    schedule_total = calculate_quotation_total(quotation_items)
    in_words = amount_to_bangla_words(base_total)

    return SupplierQuotation(
        supplier_id=supplier_id,
        supplier_name=supplier_name,
        quotation_no=quotation_no or f"SIM-{supplier_id.upper()}",
        quotation_date=quotation_date,
        template_filename=template_filename,
        items=quotation_items,
        total_amount=base_total,
        schedule_total=schedule_total,
        adjustment_percentage=adj_dec,
        amount_in_words=in_words,
        is_simulation=True,
        simulation_label="SIMULATION / NOT AN ACTUAL SUPPLIER QUOTATION",
    )


def compare_quotations(quotations: List[SupplierQuotation]) -> QuotationComparison:
    """
    Mathematical comparison of supplier quotations against the lowest quotation (Quotation 1).
    Calculates differences and percentage differences without tender bias or winner designation.
    """
    if not quotations:
        return QuotationComparison()

    valid_quotes = [q for q in quotations if q.total_amount > 0]
    if not valid_quotes:
        return QuotationComparison()

    lowest_q = min(valid_quotes, key=lambda q: q.total_amount)
    lowest_amount = lowest_q.total_amount

    comparison_items = []
    for q in quotations:
        diff = q.total_amount - lowest_amount
        pct_diff = Decimal("0")
        if lowest_amount > 0:
            pct_diff = (diff / lowest_amount) * Decimal("100")
            pct_diff = pct_diff.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

        comparison_items.append(
            QuotationComparisonItem(
                supplier_id=q.supplier_id,
                supplier_name=q.supplier_name,
                quotation_no=q.quotation_no,
                total_amount=q.total_amount,
                diff_from_lowest=diff,
                pct_diff_from_lowest=pct_diff,
                is_lowest=(q.supplier_id == lowest_q.supplier_id),
            )
        )

    return QuotationComparison(
        comparisons=comparison_items,
        lowest_supplier_id=lowest_q.supplier_id,
        lowest_supplier_name=lowest_q.supplier_name,
        lowest_amount=lowest_amount,
    )


def build_three_quotation_package(
    items: List[ProcurementItem],
    q2_adjustment_pct: Union[Decimal, float, int],
    q3_adjustment_pct: Union[Decimal, float, int],
    supplier_names: Optional[Dict[str, str]] = None,
    quotation_numbers: Optional[Dict[str, str]] = None,
    quotation_dates: Optional[Dict[str, str]] = None,
    templates: Optional[Dict[str, str]] = None,
    is_simulation: bool = False,
) -> ThreeQuotationPackage:
    """
    Single Source of Truth Coordinator:
    Constructs the entire three-quotation workflow:
    1. Quotation 1 (Base rates)
    2. Quotation 2 (+3-10% item rates)
    3. Quotation 3 (+3-10% item rates)
    4. Estimate (derived directly from Quotation 1)
    5. Quotation Comparison
    """
    names = supplier_names or {
        "supplier_1": "‡gmvm© i‡qj †÷kbvix",
        "supplier_2": "‡gmvm© wgRvb GÐ eªv`vim",
        "supplier_3": "‡gmvm© jybv †÷kbvix",
    }
    q_nos = quotation_numbers or {
        "supplier_1": "Q1-01",
        "supplier_2": "Q2-02",
        "supplier_3": "Q3-03",
    }
    dates = quotation_dates or {
        "supplier_1": "24-09-2026",
        "supplier_2": "24-09-2026",
        "supplier_3": "24-09-2026",
    }
    tmpl = templates or {
        "supplier_1": "Stationary-1.docx",
        "supplier_2": "Stationary-2.docx",
        "supplier_3": "Stationary-3.docx",
    }

    # 1. Build Quotation 1 from normalized items
    q1_items = [
        QuotationItem(
            serial_no=it.serial_no,
            description=it.description,
            unit=it.unit,
            quantity=it.quantity,
            supplier_rate=it.base_rate,
        )
        for it in items
    ]
    q1_base_total = calculate_quotation_base_total(q1_items)
    q1_schedule_total = calculate_quotation_total(q1_items)
    q1_in_words = amount_to_bangla_words(q1_base_total)

    q1 = SupplierQuotation(
        supplier_id="supplier_1",
        supplier_name=names["supplier_1"],
        quotation_no=q_nos["supplier_1"],
        quotation_date=dates["supplier_1"],
        template_filename=tmpl["supplier_1"],
        items=q1_items,
        total_amount=q1_base_total,
        schedule_total=q1_schedule_total,
        adjustment_percentage=Decimal("0.0"),
        amount_in_words=q1_in_words,
        is_simulation=is_simulation,
    )

    # 2. Build Quotation 2 (adjusted rates)
    q2 = generate_adjusted_quotation(
        base_quotation=q1,
        adjustment_pct=q2_adjustment_pct,
        supplier_id="supplier_2",
        supplier_name=names["supplier_2"],
        template_filename=tmpl["supplier_2"],
        quotation_no=q_nos["supplier_2"],
        quotation_date=dates["supplier_2"],
        is_simulation=is_simulation,
    )

    # 3. Build Quotation 3 (adjusted rates)
    q3 = generate_adjusted_quotation(
        base_quotation=q1,
        adjustment_pct=q3_adjustment_pct,
        supplier_id="supplier_3",
        supplier_name=names["supplier_3"],
        template_filename=tmpl["supplier_3"],
        quotation_no=q_nos["supplier_3"],
        quotation_date=dates["supplier_3"],
        is_simulation=is_simulation,
    )

    # 4. Calculate Estimate from Quotation 1
    estimate = calculate_estimate_from_quotation(q1)

    # 5. Quotation Comparison
    comparison = compare_quotations([q1, q2, q3])

    return ThreeQuotationPackage(
        quotation_1=q1,
        quotation_2=q2,
        quotation_3=q3,
        estimate=estimate,
        comparison=comparison,
        q2_adjustment_pct=Decimal(str(q2_adjustment_pct)),
        q3_adjustment_pct=Decimal(str(q3_adjustment_pct)),
    )
