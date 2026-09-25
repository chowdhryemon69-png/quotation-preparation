"""
Centralized Pricing Engine for Supplier Quotations.

Core Responsibilities:
1. Enforce Single Source of Truth:
   Procurement Record Items (Estimate base rates) -> Quotation 1 -> Quotation 2 -> Quotation 3
2. Deterministic rate calculations:
   - Quotation 1 (L1 / Lowest Bidder): Base Rate
   - Quotation 2: Slightly higher than Quotation 1
   - Quotation 3: Slightly higher than Quotation 2
3. Invariant:
   For every item with base_rate > 0:
       Rate_1 < Rate_2 < Rate_3
   This strict inequality is mathematically guaranteed across all integer and fractional rates.
"""

from decimal import Decimal, ROUND_HALF_UP
from typing import List, Tuple, Dict, Union
from src.core.models import ProcurementItem, QuotationItem


MONEY_EXPONENT = Decimal("1")
RATE_EXPONENT = Decimal("0.01")

# Default small markup factors (~1.85% to 2% modest increment)
Q2_MARKUP_RATE = Decimal("0.0185")
Q3_MARKUP_RATE = Decimal("0.0195")


def calculate_quotation_item_rates(
    base_rate: Union[Decimal, float, int],
    q2_markup: Decimal = Q2_MARKUP_RATE,
    q3_markup: Decimal = Q3_MARKUP_RATE,
) -> Tuple[Decimal, Decimal, Decimal]:
    """
    Calculate deterministic rates for Quotation 1, 2, and 3 for a single item,
    directly derived from the official Estimate base rate.

    Guarantees:
    For any base_rate > 0:
        1. Rate 1 == base_rate (Quotation 1 is EXACTLY the Estimate base unit rate).
        2. Rate 1 < Rate 2 < Rate 3 strictly holds with small, reasonable increments.
    For base_rate == 0:
        Rate 1 == Rate 2 == Rate 3 == 0.
    """
    dec_base = Decimal(str(base_rate))
    if dec_base <= Decimal("0"):
        return Decimal("0"), Decimal("0"), Decimal("0")

    q1 = dec_base
    is_integer = (dec_base == dec_base.to_integral())

    if is_integer:
        d2 = max(Decimal("1"), Decimal(int(round(q1 * q2_markup))))
        q2 = q1 + d2
        d3 = max(Decimal("1"), Decimal(int(round(q2 * q3_markup))))
        q3 = q2 + d3
    else:
        d2 = max(Decimal("0.05"), (q1 * q2_markup).quantize(RATE_EXPONENT, rounding=ROUND_HALF_UP))
        q2 = (q1 + d2).quantize(RATE_EXPONENT, rounding=ROUND_HALF_UP)
        d3 = max(Decimal("0.05"), (q2 * q3_markup).quantize(RATE_EXPONENT, rounding=ROUND_HALF_UP))
        q3 = (q2 + d3).quantize(RATE_EXPONENT, rounding=ROUND_HALF_UP)

    # Invariant safety enforcement: strict inequality
    step = Decimal("1") if is_integer else Decimal("0.05")
    if q2 <= q1:
        q2 = q1 + step
    if q3 <= q2:
        q3 = q2 + step

    return q1, q2, q3


def generate_quotation_items_for_variant(
    items: List[ProcurementItem],
    variant: int,
) -> List[QuotationItem]:
    """
    Generate QuotationItem list for a specific quotation variant (1, 2, or 3).
    """
    if variant not in (1, 2, 3):
        raise ValueError(f"Invalid quotation variant: {variant}. Expected 1, 2, or 3.")

    quotation_items: List[QuotationItem] = []
    for item in items:
        r1, r2, r3 = calculate_quotation_item_rates(item.base_rate)
        if variant == 1:
            v_rate = r1
        elif variant == 2:
            v_rate = r2
        else:
            v_rate = r3

        quotation_items.append(
            QuotationItem(
                serial_no=item.serial_no,
                description=item.description,
                specification=item.specification or "",
                unit=item.unit,
                quantity=item.quantity,
                supplier_rate=v_rate,
            )
        )
    return quotation_items


def calculate_all_quotation_rates(
    items: List[ProcurementItem],
) -> Dict[int, List[Decimal]]:
    """
    Calculate and return rates for all three variants for verification and reporting.
    Returns: {1: [rates...], 2: [rates...], 3: [rates...]}
    """
    q1_rates: List[Decimal] = []
    q2_rates: List[Decimal] = []
    q3_rates: List[Decimal] = []

    for item in items:
        r1, r2, r3 = calculate_quotation_item_rates(item.base_rate)
        q1_rates.append(r1)
        q2_rates.append(r2)
        q3_rates.append(r3)

    return {
        1: q1_rates,
        2: q2_rates,
        3: q3_rates,
    }
