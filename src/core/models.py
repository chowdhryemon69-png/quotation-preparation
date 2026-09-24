"""
Domain Models for Quotation Preparation System.

These models serve as clean data contracts between the User Interface,
the Calculation Engine, and the Document Generation modules.

NOTE: Specific fields will be refined and mapped once actual quotation pads,
estimate formats, and calculation rules are provided by the user.
"""

from dataclasses import dataclass, field
from typing import List, Dict, Any, Optional
from decimal import Decimal


@dataclass
class ProcurementItem:
    """Represents an item within a procurement request."""
    serial_no: int
    item_description: str
    quantity: float
    unit: str
    remarks: Optional[str] = None
    extra_fields: Dict[str, Any] = field(default_factory=dict)


@dataclass
class ProcurementRequest:
    """Represents the raw procurement information input by the user."""
    category_id: str
    reference_no: str
    request_date: str
    total_estimated_cost: Decimal
    items: List[ProcurementItem] = field(default_factory=list)
    metadata: Dict[str, Any] = field(default_factory=dict)


@dataclass
class QuotationData:
    """
    Represents the populated data structure for a single quotation.
    This will be passed directly to the document template engine.
    """
    quotation_index: int  # 1, 2, or 3
    category_id: str
    date: str
    items: List[Dict[str, Any]] = field(default_factory=list)
    total_amount: Optional[Decimal] = None
    custom_fields: Dict[str, Any] = field(default_factory=dict)


@dataclass
class EstimateData:
    """
    Represents the populated data structure for an official estimate document.
    """
    category_id: str
    reference_no: str
    date: str
    total_estimated_cost: Decimal
    items: List[Dict[str, Any]] = field(default_factory=list)
    custom_fields: Dict[str, Any] = field(default_factory=dict)
