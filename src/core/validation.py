"""
Input Validation Module for Procurement Requests, Items, and Quotations (Milestone 2).

Provides comprehensive validation checks for:
- Missing descriptions or units
- Invalid/negative quantities or rates
- Duplicate serial numbers
- Duplicate supplier quotation numbers
- Empty supplier metadata
- Invalid dates
- Three-Quotation Workflow Validation:
  - Quotation 1, 2, and 3 existence
  - Adjustment percentage bounds [3.0%, 10.0%]
  - Rate hierarchy (Q2 > Q1, Q3 > Q1)
  - Strict schedule alignment (identical serials, descriptions, quantities, units)
  - Non-zero, non-negative supplier rates
"""

from typing import List, Tuple, Optional
from decimal import Decimal
from datetime import datetime
from src.core.models import ProcurementItem, SupplierQuotation, ProcurementRequest, ProcurementRecord
from src.core.categories import is_valid_procurement_type, is_valid_procurement_subtype, get_procurement_types

MIN_ADJUSTMENT_PCT = Decimal("3.0")
MAX_ADJUSTMENT_PCT = Decimal("10.0")


class ValidationError(Exception):
    """Raised when one or more domain validation rules are violated."""
    def __init__(self, errors: List[str]):
        super().__init__("; ".join(errors))
        self.errors = errors


def validate_item(item: ProcurementItem) -> List[str]:
    """Validate a single procurement item."""
    errors = []
    if not item.description or not item.description.strip():
        errors.append(f"Item #{item.serial_no}: Description is required.")

    if not item.unit or not item.unit.strip():
        errors.append(f"Item #{item.serial_no}: Unit of measurement is required.")

    if item.quantity <= Decimal("0"):
        errors.append(f"Item #{item.serial_no}: Quantity must be greater than zero (found: {item.quantity}).")

    if item.base_rate <= Decimal("0"):
        errors.append(f"Item #{item.serial_no}: Rate must be greater than zero (found: {item.base_rate}).")

    return errors


def validate_date(date_str: str, field_name: str = "Date") -> List[str]:
    """Validate date format (supports DD-MM-YYYY, YYYY-MM-DD, or DD/MM/YYYY)."""
    if not date_str or not date_str.strip():
        return [f"{field_name} cannot be empty."]

    cleaned = date_str.strip()
    valid = False
    for fmt in ("%d-%m-%Y", "%Y-%m-%d", "%d/%m/%Y", "%d.%m.%Y"):
        try:
            datetime.strptime(cleaned, fmt)
            valid = True
            break
        except ValueError:
            pass

    if not valid:
        return [f"{field_name} '{date_str}' is invalid. Expected format: DD-MM-YYYY or YYYY-MM-DD."]
    return []


def validate_adjustment_percentage(percentage: Decimal, quotation_name: str = "Quotation") -> List[str]:
    """Validate that an adjustment percentage is strictly between 3.0% and 10.0%."""
    errors = []
    if percentage < MIN_ADJUSTMENT_PCT or percentage > MAX_ADJUSTMENT_PCT:
        errors.append(
            f"{quotation_name} adjustment percentage must be between {MIN_ADJUSTMENT_PCT}% and {MAX_ADJUSTMENT_PCT}% "
            f"(received: {percentage}%)."
        )
    return errors


def validate_three_quotation_workflow(
    q1: Optional[SupplierQuotation],
    q2: Optional[SupplierQuotation],
    q3: Optional[SupplierQuotation],
    q2_adjustment_pct: Optional[Decimal] = None,
    q3_adjustment_pct: Optional[Decimal] = None,
) -> Tuple[bool, List[str]]:
    """
    Validate the complete Three-Quotation Workflow integrity.
    Verifies:
    1. Quotation 1, 2, and 3 all exist.
    2. Adjustment percentages are within [3.0%, 10.0%].
    3. Item schedules across Q1, Q2, Q3 have identical serials, descriptions, quantities, and units.
    4. Supplier rates are strictly positive.
    5. No duplicate serial numbers.
    6. Monotonic total hierarchy (Q2 > Q1, Q3 > Q1 when adjustments > 0).
    """
    errors = []

    # 1. Existence check
    if q1 is None:
        errors.append("Quotation 1 (Base Quotation) must exist.")
    if q2 is None:
        errors.append("Quotation 2 must exist.")
    if q3 is None:
        errors.append("Quotation 3 must exist.")

    if errors:
        return False, errors

    # 2. Adjustment percentages check
    if q2_adjustment_pct is not None:
        errors.extend(validate_adjustment_percentage(q2_adjustment_pct, "Quotation 2"))
    if q3_adjustment_pct is not None:
        errors.extend(validate_adjustment_percentage(q3_adjustment_pct, "Quotation 3"))

    # 3. Items count match
    n1, n2, n3 = len(q1.items), len(q2.items), len(q3.items)
    if not (n1 == n2 == n3):
        errors.append(f"Item counts mismatch across quotations: Q1={n1}, Q2={n2}, Q3={n3}.")
        return False, errors

    if n1 == 0:
        errors.append("Quotations must contain at least one procurement item.")
        return False, errors

    # 4. Schedule item alignment & non-zero rates
    seen_serials = set()
    for i in range(n1):
        it1 = q1.items[i]
        it2 = q2.items[i]
        it3 = q3.items[i]

        # Duplicate serial check
        if it1.serial_no in seen_serials:
            errors.append(f"Duplicate serial number #{it1.serial_no} detected.")
        seen_serials.add(it1.serial_no)

        # Serial match
        if not (it1.serial_no == it2.serial_no == it3.serial_no):
            errors.append(f"Item #{i+1}: Serial number mismatch across quotations (Q1={it1.serial_no}, Q2={it2.serial_no}, Q3={it3.serial_no}).")

        # Description match
        if not (it1.description == it2.description == it3.description):
            errors.append(f"Item #{it1.serial_no}: Description mismatch across quotations.")

        # Quantity match
        if not (it1.quantity == it2.quantity == it3.quantity):
            errors.append(f"Item #{it1.serial_no}: Quantity mismatch across quotations (Q1={it1.quantity}, Q2={it2.quantity}, Q3={it3.quantity}).")

        # Unit match
        if not (it1.unit == it2.unit == it3.unit):
            errors.append(f"Item #{it1.serial_no}: Unit mismatch across quotations (Q1='{it1.unit}', Q2='{it2.unit}', Q3='{it3.unit}').")

        # Positive rate checks
        if it1.supplier_rate <= Decimal("0"):
            errors.append(f"Item #{it1.serial_no}: Quotation 1 rate must be greater than zero (found: {it1.supplier_rate}).")
        if it2.supplier_rate <= Decimal("0"):
            errors.append(f"Item #{it2.serial_no}: Quotation 2 rate must be greater than zero (found: {it2.supplier_rate}).")
        if it3.supplier_rate <= Decimal("0"):
            errors.append(f"Item #{it3.serial_no}: Quotation 3 rate must be greater than zero (found: {it3.supplier_rate}).")

    # 5. Total hierarchy checks
    if q2_adjustment_pct is not None and q2_adjustment_pct > Decimal("0"):
        if q2.total_amount <= q1.total_amount:
            errors.append(f"Quotation 2 total ({q2.total_amount}) must be greater than Quotation 1 total ({q1.total_amount}) when adjustment is {q2_adjustment_pct}%.")

    if q3_adjustment_pct is not None and q3_adjustment_pct > Decimal("0"):
        if q3.total_amount <= q1.total_amount:
            errors.append(f"Quotation 3 total ({q3.total_amount}) must be greater than Quotation 1 total ({q1.total_amount}) when adjustment is {q3_adjustment_pct}%.")

    return len(errors) == 0, errors


def validate_procurement_request(request: ProcurementRequest) -> Tuple[bool, List[str]]:
    """
    Validate the entire procurement request before generating documents.
    Returns: (is_valid, list_of_error_messages)
    """
    errors = []

    if not request.reference_no or not request.reference_no.strip():
        errors.append("Procurement Reference Number is required.")

    if request.request_date:
        errors.extend(validate_date(request.request_date, "Request Date"))

    if not request.items:
        errors.append("At least one procurement item is required.")
    else:
        seen_serials = set()
        for item in request.items:
            if item.serial_no in seen_serials:
                errors.append(f"Duplicate serial number #{item.serial_no} detected.")
            seen_serials.add(item.serial_no)
            errors.extend(validate_item(item))

    if request.suppliers:
        seen_quote_nos = set()
        for idx, sup in enumerate(request.suppliers):
            if not sup.supplier_name or not sup.supplier_name.strip():
                errors.append(f"Supplier #{idx+1}: Supplier name is required.")

            if sup.quotation_no:
                q_no = sup.quotation_no.strip()
                if q_no in seen_quote_nos:
                    errors.append(f"Duplicate quotation number '{q_no}' for supplier '{sup.supplier_name}'.")
                seen_quote_nos.add(q_no)

            if sup.quotation_date:
                errors.extend(validate_date(sup.quotation_date, f"Supplier {sup.supplier_name} Quotation Date"))

    return len(errors) == 0, errors


def validate_procurement_record(record: ProcurementRecord) -> Tuple[bool, List[str]]:
    """
    Validate a complete ProcurementRecord from the procurement entry system.
    Checks:
    1. Date is valid
    2. Title is not empty
    3. Procurement type is valid
    4. Procurement subtype belongs to the selected type
    5. At least one item exists
    6. All item descriptions, units, quantities, and rates are valid
    7. No duplicate serial numbers
    """
    errors = []

    if not record.title or not record.title.strip():
        errors.append("Procurement title / subject is required.")

    if not record.date or not record.date.strip():
        errors.append("Procurement date is required.")
    else:
        errors.extend(validate_date(record.date, "Procurement Date"))

    if not record.procurement_type or not record.procurement_type.strip():
        errors.append("Procurement type is required.")
    elif not is_valid_procurement_type(record.procurement_type):
        valid_types = ", ".join(get_procurement_types())
        errors.append(f"Invalid procurement type '{record.procurement_type}'. Must be one of: {valid_types}.")
    else:
        # Check subtype
        if not record.procurement_subtype or not record.procurement_subtype.strip():
            errors.append(f"Procurement sub-type is required for type '{record.procurement_type}'.")
        elif not is_valid_procurement_subtype(record.procurement_type, record.procurement_subtype):
            errors.append(
                f"Invalid sub-type '{record.procurement_subtype}' for procurement type '{record.procurement_type}'."
            )

    if not record.items:
        errors.append("At least one procurement item is required.")
    else:
        seen_serials = set()
        for item in record.items:
            if item.serial_no in seen_serials:
                errors.append(f"Duplicate serial number #{item.serial_no} detected.")
            seen_serials.add(item.serial_no)
            errors.extend(validate_item(item))

    return len(errors) == 0, errors

