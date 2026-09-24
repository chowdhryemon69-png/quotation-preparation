"""
Domain Data Models for Quotation Preparation System.

Defines normalized, strongly-typed data contracts for:
- Procurement Items and Requests
- Official Estimate and its tax/overhead calculation components
- Supplier Quotations (Actual and Simulation modes)
- Comparative evaluation structures
"""

from decimal import Decimal
from typing import List, Optional, Dict, Any
from pydantic import BaseModel, Field


class ProcurementItem(BaseModel):
    """
    Normalized item within a procurement request.
    Shared across both Estimate generation and all 3 Supplier Quotations.
    """
    serial_no: int = Field(gt=0, description="1-based item serial index")
    description: str = Field(min_length=1, description="Item specification / name")
    quantity: Decimal = Field(gt=0, description="Procurement required quantity")
    unit: str = Field(min_length=1, description="Unit of measurement, e.g. প্রতিটি, প্রতি ডজন")
    base_rate: Decimal = Field(ge=0, description="Base estimated unit rate (Tk)")

    @property
    def line_total(self) -> Decimal:
        """Line total = Quantity × Base Rate."""
        return self.quantity * self.base_rate


class EstimateSummary(BaseModel):
    """
    Summary breakdown of the official procurement estimate.
    Preserves individual tax and cost percentages separately in the model
    even when displayed as a combined 17% row in the estimate document.
    """
    items: List[ProcurementItem]
    subtotal: Decimal = Field(description="Items subtotal = SUM(Quantity × Base Rate)")

    # 1. Contractor Profit (Default 10%)
    profit_rate: Decimal = Field(default=Decimal("0.10"))
    profit_amount: Decimal

    # 2. Establishment Cost (Default 2%)
    establishment_rate: Decimal = Field(default=Decimal("0.02"))
    establishment_amount: Decimal

    # 3. Income Tax / AIT (Default 5%)
    income_tax_rate: Decimal = Field(default=Decimal("0.05"))
    income_tax_amount: Decimal

    # Combined Additions (Profit + Establishment + Income Tax = 17%)
    combined_addition_rate: Decimal = Field(default=Decimal("0.17"))
    combined_addition_amount: Decimal

    # Net amount before VAT
    net_before_vat: Decimal

    # 4. Gross-Inclusive VAT (Default 10%)
    vat_rate: Decimal = Field(default=Decimal("0.10"))
    vat_amount: Decimal

    # Grand Total
    grand_total: Decimal
    amount_in_words: str


class QuotationItem(BaseModel):
    """
    Individual item line in a Supplier Quotation.
    Derives from the normalized ProcurementItem.
    Quantity is always 1 (১) representing the supplier's unit rate schedule.
    """
    serial_no: int
    description: str
    unit: str
    quantity: Decimal = Field(default=Decimal("1"), description="Unit schedule constant: 1")
    supplier_rate: Decimal = Field(ge=0, description="Unit rate offered by this supplier")

    @property
    def line_amount(self) -> Decimal:
        """Quantity (1) × Supplier Rate."""
        return self.quantity * self.supplier_rate


class SupplierQuotation(BaseModel):
    """
    Complete supplier quotation record for one of the three suppliers.
    Supports both Actual Supplier Quotation mode and Simulation mode.
    """
    supplier_id: str = Field(description="Internal ID e.g. supplier_1, supplier_2, supplier_3")
    supplier_name: str = Field(description="Official business name e.g. M/s Royal Stationery")
    quotation_no: str = Field(default="", description="Reference / Quotation number")
    quotation_date: str = Field(default="", description="Quotation submission date")
    template_filename: str = Field(description="Associated pad template e.g. Stationary-1.docx")
    items: List[QuotationItem] = Field(default_factory=list)
    total_amount: Decimal = Field(default=Decimal("0"))
    amount_in_words: str = Field(default="")

    # Simulation / Planning flags
    is_simulation: bool = Field(default=False)
    simulation_label: Optional[str] = Field(default=None)


class QuotationComparisonItem(BaseModel):
    """Comparative metric for a single supplier quotation against the lowest."""
    supplier_id: str
    supplier_name: str
    quotation_no: str
    total_amount: Decimal
    diff_from_lowest: Decimal = Field(ge=0)
    pct_diff_from_lowest: Decimal = Field(ge=0)
    is_lowest: bool = False


class QuotationComparison(BaseModel):
    """
    Mathematical comparison of the three supplier quotations.
    Provides clear analytical insight without designating a tender winner.
    """
    comparisons: List[QuotationComparisonItem] = Field(default_factory=list)
    lowest_supplier_id: Optional[str] = None
    lowest_supplier_name: Optional[str] = None
    lowest_amount: Optional[Decimal] = None


class CommitteeMember(BaseModel):
    """Member of the specification, estimation, or approval committee."""
    name: str
    employee_id: str
    designation: str
    department: str
    office: str


class ProcurementRequest(BaseModel):
    """
    Complete procurement package input containing all parameters needed
    to generate the Estimate and all three Supplier Quotations.
    """
    category_id: str = "stationery"
    reference_no: str = ""
    request_date: str = ""
    subject: str = ""
    items: List[ProcurementItem] = Field(default_factory=list)
    suppliers: List[SupplierQuotation] = Field(default_factory=list)
    metadata: Dict[str, Any] = Field(default_factory=dict)
