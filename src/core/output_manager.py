"""
Output Manager Module for Quotation Preparation.

Handles:
1. Title-based output folder path generation: output/<SANITIZED_TITLE>/
2. Safe Windows folder name sanitization:
   - Illegal characters: < > : " / \\ | ? *
   - Control characters (0-31)
   - Windows reserved device names: CON, PRN, AUX, NUL, COM1-9, LPT1-9
   - Trailing dots and spaces
   - Maximum length capping (150 chars)
3. Standard output filenames:
   - Estimate: 'Estimate.docx'
   - Quotations: 'Quotation.docx' or 'Quotation_1.docx', 'Quotation_2.docx', etc.
   - Bazar Committee Order: 'Bazar Committee Order.docx'
"""

import os
import re
from pathlib import Path
from typing import Optional

PROJECT_ROOT = Path("D:/Quotation Preparation")
DEFAULT_OUTPUT_BASE = PROJECT_ROOT / "output"

# Windows reserved device names
WINDOWS_RESERVED_NAMES = {
    "CON", "PRN", "AUX", "NUL",
    "COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9",
    "LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9",
}

# Standard filenames
ESTIMATE_FILENAME = "Estimate.docx"
QUOTATION_FILENAME = "Quotation.docx"
BAZAR_COMMITTEE_ORDER_FILENAME = "Bazar_Committee_Order.docx"
EGP_TECH_SPEC_FILENAME = "eGP_Technical_Specification.csv"
EGP_PRICE_SCHEDULE_FILENAME = "eGP_Price_Schedule_of_Goods.csv"
EGP_BOQ_FILENAME = "eGP_BOQ.csv"


def sanitize_folder_name(title: str, max_length: int = 150) -> str:
    """
    Sanitize a title string into a safe, valid Windows directory name.
    
    Rules applied:
    1. If title is empty or whitespace, return fallback 'Untitled_Procurement'.
    2. Remove or replace ASCII control characters (0-31).
    3. Replace Windows illegal filename characters: < > : " / \\ | ? * with underscore.
    4. Collapse multiple consecutive spaces/underscores into single separator.
    5. Strip leading and trailing spaces and dots (invalid in Windows path components).
    6. Check for Windows reserved device names (CON, PRN, AUX, NUL, COM1-9, LPT1-9).
       If reserved, append '_dir'.
    7. Cap maximum length safely without leaving trailing dot or space.
    8. If sanitized string ends up empty, return 'Untitled_Procurement'.
    """
    if not title or not title.strip():
        return "Untitled_Procurement"

    s = title.strip()

    # 1. Remove ASCII control chars (0x00 - 0x1F)
    s = re.sub(r"[\x00-\x1f]", "", s)

    # 2. Replace illegal Windows characters: < > : " / \ | ? *
    s = re.sub(r'[<>:"/\\|?*]', "_", s)

    # 3. Collapse multiple spaces and multiple underscores
    s = re.sub(r"\s+", " ", s)
    s = re.sub(r"_+", "_", s)

    # 4. Strip leading and trailing dots and spaces
    s = s.strip(". ")

    # 5. Check if base name matches a Windows reserved device name
    upper_base = s.split(".")[0].upper()
    if upper_base in WINDOWS_RESERVED_NAMES:
        s = f"{s}_dir"

    # 6. Length capping
    if len(s) > max_length:
        s = s[:max_length].rstrip(". ")

    # 7. Final fallback if empty
    if not s:
        return "Untitled_Procurement"

    return s


def get_procurement_output_dir(
    title: str,
    base_output_dir: Optional[Path] = None,
    create_if_missing: bool = True,
) -> Path:
    """
    Return the directory path for a procurement's output files:
    output/<SANITIZED_TITLE>/
    
    If create_if_missing is True, the directory is created if it does not exist.
    """
    base = base_output_dir or DEFAULT_OUTPUT_BASE
    folder_name = sanitize_folder_name(title)
    target_dir = base / folder_name

    if create_if_missing:
        target_dir.mkdir(parents=True, exist_ok=True)

    return target_dir


def get_estimate_output_path(
    title: str,
    base_output_dir: Optional[Path] = None,
    create_dir: bool = True,
) -> Path:
    """Return the output Path for the Estimate document: output/<TITLE>/Estimate.docx"""
    target_dir = get_procurement_output_dir(title, base_output_dir, create_if_missing=create_dir)
    return target_dir / ESTIMATE_FILENAME


def get_quotation_output_path(
    title: str,
    supplier_index: Optional[int] = None,
    base_output_dir: Optional[Path] = None,
    create_dir: bool = True,
) -> Path:
    """
    Return the output Path for a Quotation document:
    If supplier_index is provided: output/<TITLE>/Quotation_<N>.docx
    If supplier_index is None: output/<TITLE>/Quotation.docx
    """
    target_dir = get_procurement_output_dir(title, base_output_dir, create_if_missing=create_dir)
    if supplier_index is not None:
        filename = f"Quotation_{supplier_index}.docx"
    else:
        filename = QUOTATION_FILENAME
    return target_dir / filename


def get_bazar_committee_order_output_path(
    title: str,
    base_output_dir: Optional[Path] = None,
    create_dir: bool = True,
) -> Path:
    """Return the output Path for the Bazar Committee Order: output/<TITLE>/Bazar_Committee_Order.docx"""
    target_dir = get_procurement_output_dir(title, base_output_dir, create_if_missing=create_dir)
    return target_dir / BAZAR_COMMITTEE_ORDER_FILENAME


def get_egp_tech_spec_output_path(
    title: str,
    base_output_dir: Optional[Path] = None,
    create_dir: bool = True,
) -> Path:
    """Return output Path for eGP Technical Specification CSV."""
    target_dir = get_procurement_output_dir(title, base_output_dir, create_if_missing=create_dir)
    return target_dir / EGP_TECH_SPEC_FILENAME


def get_egp_price_schedule_output_path(
    title: str,
    base_output_dir: Optional[Path] = None,
    create_dir: bool = True,
) -> Path:
    """Return output Path for eGP Price Schedule of Goods CSV."""
    target_dir = get_procurement_output_dir(title, base_output_dir, create_if_missing=create_dir)
    return target_dir / EGP_PRICE_SCHEDULE_FILENAME


def get_egp_boq_output_path(
    title: str,
    base_output_dir: Optional[Path] = None,
    create_dir: bool = True,
) -> Path:
    """Return output Path for eGP BOQ CSV."""
    target_dir = get_procurement_output_dir(title, base_output_dir, create_if_missing=create_dir)
    return target_dir / EGP_BOQ_FILENAME
