"""
Domain Data Models for Quotation Preparation System (Milestone 2).

Defines normalized, strongly-typed data contracts for:
- Normalized Procurement Items (Single Source of Truth)
- Quotation Items & Supplier Quotations (Q1 Base, Q2 Adjusted, Q3 Adjusted)
- Three-Quotation Workflow Package
- Official Estimate and its tax/overhead calculation components
- Comparative evaluation structures
"""

from decimal import Decimal
from typing import List, Optional, Dict, Any
from pydantic import BaseModel, Field


class ProcurementItem(BaseModel):
    """
    Normalized item within a procurement request.
    Single Source of Truth: shared across Estimate and all 3 Supplier Quotations.
    """
    serial_no: int = Field(gt=0, description="1-based item serial index")
    description: str = Field(min_length=1, description="Item specification / name")
    specification: str = Field(default="", description="Technical specification / details")
    quantity: Decimal = Field(gt=0, description="Procurement required quantity")
    unit: str = Field(min_length=1, description="Unit of measurement, e.g. প্রতিটি, প্রতি ডজন")
    base_rate: Decimal = Field(ge=0, description="Base estimated unit rate (Tk) = Quotation 1 Rate")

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
    subtotal: Decimal = Field(description="Estimate Base Value = SUM(Quantity × Q1 Unit Rate)")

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
    """
    serial_no: int
    description: str
    specification: str = Field(default="", description="Technical specification / details")
    unit: str
    quantity: Decimal = Field(default=Decimal("1"), description="Procurement required quantity")
    supplier_rate: Decimal = Field(ge=0, description="Unit rate offered by this supplier")

    @property
    def line_amount(self) -> Decimal:
        """Item Line Total = Quantity × Supplier Rate."""
        return self.quantity * self.supplier_rate


class SupplierQuotation(BaseModel):
    """
    Complete supplier quotation record for one of the three suppliers.
    Supports Quotation 1 (Base), Quotation 2 (+3-10%), and Quotation 3 (+3-10%).
    """
    supplier_id: str = Field(description="Internal ID e.g. supplier_1, supplier_2, supplier_3")
    supplier_name: str = Field(description="Official business name e.g. M/s Royal Stationery")
    quotation_no: str = Field(default="", description="Reference / Quotation number")
    quotation_date: str = Field(default="", description="Quotation submission date")
    template_filename: str = Field(description="Associated pad template e.g. Stationary-1.docx")
    items: List[QuotationItem] = Field(default_factory=list)
    total_amount: Decimal = Field(default=Decimal("0"), description="Quotation Total = SUM(Line Totals)")
    schedule_total: Decimal = Field(default=Decimal("0"), description="Quotation Schedule Total = SUM(Supplier Rates)")
    adjustment_percentage: Optional[Decimal] = Field(default=None, description="Configurable % adjustment over Q1")
    amount_in_words: str = Field(default="")

    # Simulation / Planning flags
    is_simulation: bool = Field(default=False)
    simulation_label: Optional[str] = Field(default=None)


class QuotationComparisonItem(BaseModel):
    """Comparative metric for a single supplier quotation against the lowest (Quotation 1)."""
    supplier_id: str
    supplier_name: str
    quotation_no: str
    total_amount: Decimal
    diff_from_lowest: Decimal = Field(ge=0)
    pct_diff_from_lowest: Decimal = Field(ge=0)
    is_lowest: bool = False


class QuotationComparison(BaseModel):
    """
    Mathematical comparison of the three supplier quotations against Q1.
    Provides clear analytical insight without designating a tender winner.
    """
    comparisons: List[QuotationComparisonItem] = Field(default_factory=list)
    lowest_supplier_id: Optional[str] = None
    lowest_supplier_name: Optional[str] = None
    lowest_amount: Optional[Decimal] = None


class ThreeQuotationPackage(BaseModel):
    """
    Complete Three-Quotation Procurement Workflow Package.
    Enforces the single source of truth architecture:
    Procurement Items -> Quotation 1 -> Estimate Base + Quotation 2 (+3-10%) + Quotation 3 (+3-10%).
    """
    quotation_1: SupplierQuotation
    quotation_2: SupplierQuotation
    quotation_3: SupplierQuotation
    estimate: EstimateSummary
    comparison: QuotationComparison
    q2_adjustment_pct: Decimal
    q3_adjustment_pct: Decimal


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


class PersonnelMember(BaseModel):
    """
    Bilingual personnel member structure for Estimate and Bazar Committee Order.
    Supports English and Bangla name and designation, plus department, office, role, and employee ID.
    """
    name_en: str = Field(default="", description="Member name in English")
    designation_en: str = Field(default="", description="Member designation in English")
    name_bn: str = Field(default="", description="Member name in Bangla")
    designation_bn: str = Field(default="", description="Member designation in Bangla")
    department: str = Field(default="", description="Department / Division")
    office: str = Field(default="", description="Office / Organization")
    role: str = Field(default="", description="Official committee or signing role")
    employee_id: str = Field(default="", description="BPDB ID / Employee ID (e.g. 1-02704)")


class EstimatePersonnel(BaseModel):
    """
    Personnel configuration specifically for Estimate document generation.
    Supports the 4 committee positions (Table 1) and 3 approval positions (Table 2),
    while maintaining backward compatibility with prepared_by / checked_by / approved_by.
    """
    # 4 Estimate Committee Positions (Table 1)
    member_secretary: Optional[PersonnelMember] = None
    member_1: Optional[PersonnelMember] = None
    member_2: Optional[PersonnelMember] = None
    chairperson: Optional[PersonnelMember] = None

    # 3 Approval Block Positions (Table 2)
    proposed_by: Optional[PersonnelMember] = None
    certified_by: Optional[PersonnelMember] = None
    approved_by: Optional[PersonnelMember] = None

    # Backward compatibility fields
    prepared_by: Optional[PersonnelMember] = None
    checked_by: Optional[PersonnelMember] = None
    members: List[PersonnelMember] = Field(default_factory=list, description="All estimate personnel members")


class BazarCommitteePersonnel(BaseModel):
    """
    Personnel configuration specifically for Bazar Committee Order document generation.
    Supports convener / president, member secretary, committee members, and ordering authority.
    """
    president: Optional[PersonnelMember] = None
    member_1: Optional[PersonnelMember] = None
    member_2: Optional[PersonnelMember] = None
    member_secretary: Optional[PersonnelMember] = None
    ordering_authority: Optional[PersonnelMember] = None
    members: List[PersonnelMember] = Field(default_factory=list, description="All committee members")


class ProcurementRecord(BaseModel):
    """
    Core procurement entry record for the data-entry interface.
    Represents user-entered procurement metadata, categorization, and line items.
    """
    date: str = Field(description="Procurement date in YYYY-MM-DD or DD-MM-YYYY format")
    title: str = Field(min_length=1, description="Procurement title or subject")
    procurement_type: str = Field(min_length=1, description="Primary procurement type, e.g. Stores, R&M, Stationery")
    procurement_subtype: str = Field(min_length=1, description="Procurement sub-type, e.g. General, Vehicle")
    items: List[ProcurementItem] = Field(default_factory=list, description="Procurement item lines")
    estimate_personnel: Optional[EstimatePersonnel] = None
    bazar_committee_personnel: Optional[BazarCommitteePersonnel] = None
    metadata: Dict[str, Any] = Field(default_factory=dict, description="Optional extra metadata")

    @property
    def base_total(self) -> Decimal:
        """Base value = sum of line totals."""
        return sum((item.line_total for item in self.items), Decimal("0"))


