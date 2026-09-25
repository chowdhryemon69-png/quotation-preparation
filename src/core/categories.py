"""
Procurement Categories and Sub-types Configuration.

Provides a centralized, configurable data structure defining all valid
procurement types, their associated sub-types, and document page specifications.
Designed to be extended dynamically without altering core calculation logic.
"""

from typing import Dict, List, Optional


# Main Procurement Categories
PROCUREMENT_CATEGORIES: Dict[str, List[str]] = {
    "Stores": [
        "General",
        "Battery",
        "Fuel",
        "Furniture",
        "Other",
    ],
    "R&M": [
        "Vehicle",
        "Heavy Vehicle",
        "Powerhouse",
        "Other",
    ],
    # Preserved for backward compatibility
    "Furniture": [
        "General",
        "Other",
    ],
    "Stationery": [
        "General",
        "Other",
    ],
}

# Standard Units
DEFAULT_UNITS: List[str] = [
    "Nos",
    "Pcs",
    "Set",
    "Lot",
    "Pair",
    "Litre",
    "Kg",
    "Meter",
    "Roll",
    "Job",
]

# Standard Page Size Configurations (Section 11)
PAGE_SIZES: Dict[str, str] = {
    "stores_estimate": "Legal",
    "r_and_m_estimate": "Legal",
    "stores_quotation": "A4",
    "r_and_m_quotation": "A4",
    "bazar_committee_order": "Sample",
}


def get_procurement_types() -> List[str]:
    """Return all configured procurement types."""
    return list(PROCUREMENT_CATEGORIES.keys())


def get_procurement_subtypes(procurement_type: str) -> List[str]:
    """Return the list of valid subtypes for a given procurement type."""
    return list(PROCUREMENT_CATEGORIES.get(procurement_type, []))


def is_valid_procurement_type(procurement_type: str) -> bool:
    """Check if a procurement type is configured."""
    return procurement_type in PROCUREMENT_CATEGORIES


def is_valid_procurement_subtype(procurement_type: str, subtype: str) -> bool:
    """Check if a subtype belongs to the specified procurement type."""
    subtypes = PROCUREMENT_CATEGORIES.get(procurement_type)
    if subtypes is None:
        return False
    return subtype in subtypes


def add_procurement_subtype(procurement_type: str, subtype: str) -> None:
    """
    Extensibility helper: Register a new subtype for an existing or new procurement type
    without modifying core code.
    """
    if procurement_type not in PROCUREMENT_CATEGORIES:
        PROCUREMENT_CATEGORIES[procurement_type] = []
    if subtype not in PROCUREMENT_CATEGORIES[procurement_type]:
        PROCUREMENT_CATEGORIES[procurement_type].append(subtype)


def get_expected_page_size(doc_type: str, procurement_type: str = "Stores") -> str:
    """Return the mandatory standard page size for a given document type."""
    clean_type = procurement_type.strip().lower().replace("&", "_and_")
    if doc_type.lower() == "estimate":
        return PAGE_SIZES.get(f"{clean_type}_estimate", "Legal")
    elif doc_type.lower() == "quotation":
        return PAGE_SIZES.get(f"{clean_type}_quotation", "A4")
    elif "bazar" in doc_type.lower():
        return PAGE_SIZES.get("bazar_committee_order", "Sample")
    return "A4"
