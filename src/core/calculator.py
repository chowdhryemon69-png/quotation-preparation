"""
Centralized Calculation Engine for Procurement Estimates and Quotations.

Adheres strictly to the verified procurement rules:
1. Estimate Line Total = Quantity × Base Unit Rate
2. Estimate Subtotal = SUM(Line Total)
3. Percentage Additions:
   - Contractor Profit: 10% of Subtotal
   - Establishment Cost: 2% of Subtotal
   - Income Tax / AIT: 5% of Subtotal
   - Combined Addition: (10% + 2% + 5%) = 17% of Subtotal
4. Gross-Inclusive 10% VAT:
   - Net Before VAT = Subtotal + Combined Addition
   - Grand Total = Net Before VAT / (1 - VAT Rate)
   - VAT = Grand Total - Net Before VAT (i.e. 10% of Grand Total)
5. Quotation Base = Estimate Item Subtotal / Item Base Rates (strictly before 17% additions and VAT)
6. Quotation Total = SUM(Supplier Unit Rates) (Unit schedule quantity = 1)
7. Quotation Comparative Analytics and Simulation Engine
"""

from decimal import Decimal, ROUND_HALF_UP
from typing import List, Union
from src.core.models import (
    ProcurementItem,
    EstimateSummary,
    QuotationItem,
    SupplierQuotation,
    QuotationComparisonItem,
    QuotationComparison,
)
from src.core.bangla_words import amount_to_bangla_words


# Centralized monetary rounding policy (standard half-up to whole Taka)
MONEY_EXPONENT = Decimal("1")
RATE_EXPONENT = Decimal("0.01")


def round_monetary(amount: Union[Decimal, float, int]) -> Decimal:
    """
    Centralized monetary rounding function.
    Rounds to whole Taka using ROUND_HALF_UP as established by the procurement samples.
    """
    dec = Decimal(str(amount))
    return dec.quantize(MONEY_EXPONENT, rounding=ROUND_HALF_UP)


def round_rate(rate: Union[Decimal, float, int]) -> Decimal:
    """Rounds a unit rate to 2 decimal places if needed, or whole if integer."""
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


def calculate_quotation_total(items: List[QuotationItem]) -> Decimal:
    """
    Quotation total = SUM(Supplier Unit Rates).
    In the quotation schedule, quantity is constant 1, so total equals the sum of rates.
    """
    total = sum(item.supplier_rate for item in items)
    return round_monetary(total)


def compare_quotations(quotations: List[SupplierQuotation]) -> QuotationComparison:
    """
    Mathematical comparison of supplier quotations against the lowest quotation.
    Calculates differences and percentage differences without predetermining tender outcomes.
    """
    if not quotations:
        return QuotationComparison()

    # Find lowest total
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
    Adjusts base rates by (1 + adjustment_pct/100).
    Explicitly tags the output as a SIMULATION.
    """
    adj_factor = Decimal("1") + (Decimal(str(adjustment_pct)) / Decimal("100"))
    quotation_items = []

    for item in base_items:
        simulated_rate = round_rate(item.base_rate * adj_factor)
        quotation_items.append(
            QuotationItem(
                serial_no=item.serial_no,
                description=item.description,
                unit=item.unit,
                quantity=Decimal("1"),
                supplier_rate=simulated_rate,
            )
        )

    total = calculate_quotation_total(quotation_items)
    in_words = amount_to_bangla_words(total)

    return SupplierQuotation(
        supplier_id=supplier_id,
        supplier_name=supplier_name,
        quotation_no=quotation_no or f"SIM-{supplier_id.upper()}",
        quotation_date=quotation_date,
        template_filename=template_filename,
        items=quotation_items,
        total_amount=total,
        amount_in_words=in_words,
        is_simulation=True,
        simulation_label="SIMULATION / NOT AN ACTUAL SUPPLIER QUOTATION",
    )
