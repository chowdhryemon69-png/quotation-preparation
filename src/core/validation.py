"""
Input Validation Module for Procurement Requests, Items, and Quotations.

Provides comprehensive validation checks for:
- Missing descriptions or units
- Invalid/negative quantities or rates
- Duplicate serial numbers
- Duplicate supplier quotation numbers
- Empty supplier metadata
- Invalid dates
"""

from typing import List, Tuple
from decimal import Decimal
from datetime import datetime
from src.core.models import ProcurementItem, SupplierQuotation, ProcurementRequest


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

    if item.base_rate < Decimal("0"):
        errors.append(f"Item #{item.serial_no}: Rate cannot be negative (found: {item.base_rate}).")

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
        # Check individual items and duplicate serials
        seen_serials = set()
        for item in request.items:
            if item.serial_no in seen_serials:
                errors.append(f"Duplicate serial number #{item.serial_no} detected.")
            seen_serials.add(item.serial_no)
            errors.extend(validate_item(item))

    # Check suppliers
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
