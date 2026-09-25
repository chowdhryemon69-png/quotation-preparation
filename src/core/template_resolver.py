"""
Centralized Template Resolver Module.

Resolves template directories and reference sample files based on:
1. Estimate Templates (by Procurement Type: Stores, R&M)
2. Quotation Templates (by Procurement Type + Sub-Type)
3. Bazar Committee Order Templates (by Procurement Type: Stores, R&M)

Follows the reference sample directory specifications:
samples/
├── estimate/
│   ├── stores/
│   └── r_and_m/
├── quotation/
│   ├── stores/
│   │   ├── general/
│   │   ├── battery/
│   │   ├── fuel/
│   │   └── furniture/
│   └── r_and_m/
│       ├── vehicle/
│       ├── heavy_vehicle/
│       └── powerhouse/
└── bazar_committee_order/
    ├── stores/
    └── r_and_m/
"""

import re
from pathlib import Path
from typing import Optional, List, Dict

PROJECT_ROOT = Path("D:/Quotation Preparation")
SAMPLES_BASE_DIR = PROJECT_ROOT / "samples"


def normalize_type_slug(procurement_type: str) -> str:
    """
    Normalize procurement type string into directory slug.
    Examples:
        'Stores' -> 'stores'
        'R&M' -> 'r_and_m'
        'r&m' -> 'r_and_m'
        'R & M' -> 'r_and_m'
    """
    s = procurement_type.strip().lower()
    s = s.replace("&", "_and_")
    s = re.sub(r"[^a-z0-9]+", "_", s)
    return s.strip("_")


def normalize_subtype_slug(subtype: str) -> str:
    """
    Normalize subtype string into directory slug.
    Examples:
        'General' -> 'general'
        'Battery' -> 'battery'
        'Fuel' -> 'fuel'
        'Furniture' -> 'furniture'
        'Vehicle' -> 'vehicle'
        'Heavy Vehicle' -> 'heavy_vehicle'
        'Powerhouse' -> 'powerhouse'
        'Electrical' -> 'electrical'
    """
    s = subtype.strip().lower()
    s = s.replace("&", "_and_")
    s = re.sub(r"[^a-z0-9]+", "_", s)
    return s.strip("_")


def get_estimate_template(
    procurement_type: str, base_dir: Optional[Path] = None
) -> Path:
    """
    Return directory Path for the Estimate template of the given procurement type.
    Stores -> samples/estimate/stores/
    R&M    -> samples/estimate/r_and_m/
    """
    root = (base_dir or PROJECT_ROOT) / "samples" / "estimate"
    type_slug = normalize_type_slug(procurement_type)
    return root / type_slug


def get_quotation_template(
    procurement_type: str, subtype: str, base_dir: Optional[Path] = None
) -> Path:
    """
    Return directory Path for the Quotation template of the given type and subtype.
    Stores + General       -> samples/quotation/stores/general/
    Stores + Battery       -> samples/quotation/stores/battery/
    Stores + Fuel          -> samples/quotation/stores/fuel/
    Stores + Furniture     -> samples/quotation/stores/furniture/
    R&M + Vehicle          -> samples/quotation/r_and_m/vehicle/
    R&M + Heavy Vehicle    -> samples/quotation/r_and_m/heavy_vehicle/
    R&M + Powerhouse       -> samples/quotation/r_and_m/powerhouse/
    """
    root = (base_dir or PROJECT_ROOT) / "samples" / "quotation"
    type_slug = normalize_type_slug(procurement_type)
    subtype_slug = normalize_subtype_slug(subtype)
    return root / type_slug / subtype_slug


def get_bazar_committee_order_template(
    procurement_type: str, base_dir: Optional[Path] = None
) -> Path:
    """
    Return directory Path for the Bazar Committee Order template.
    Stores -> samples/bazar_committee_order/stores/
    R&M    -> samples/bazar_committee_order/r_and_m/
    """
    root = (base_dir or PROJECT_ROOT) / "samples" / "bazar_committee_order"
    type_slug = normalize_type_slug(procurement_type)
    return root / type_slug


def resolve_template_directory(
    doc_type: str,
    procurement_type: str,
    subtype: Optional[str] = None,
    base_dir: Optional[Path] = None,
) -> Path:
    """
    Unified template resolver helper.
    doc_type: 'estimate', 'quotation', or 'bazar_committee_order'
    """
    clean_doc = doc_type.strip().lower().replace(" ", "_").replace("-", "_")
    if clean_doc in ("estimate", "est"):
        return get_estimate_template(procurement_type, base_dir=base_dir)
    elif clean_doc in ("quotation", "quote"):
        if not subtype:
            raise ValueError(f"Sub-type required to resolve quotation template for '{procurement_type}'")
        return get_quotation_template(procurement_type, subtype, base_dir=base_dir)
    elif "bazar" in clean_doc:
        return get_bazar_committee_order_template(procurement_type, base_dir=base_dir)
    else:
        raise ValueError(f"Unknown document type for template resolution: '{doc_type}'")


def find_template_file(
    template_dir: Path, preferred_names: Optional[List[str]] = None
) -> Optional[Path]:
    """
    Search a template directory for an existing DOCX template file.
    Prefers 'sample.docx' or any user-provided names, then falls back to any .docx found.
    """
    if not template_dir.exists() or not template_dir.is_dir():
        return None

    names = preferred_names or ["sample.docx", "sample final.docx", "estimate final.docx"]
    for name in names:
        candidate = template_dir / name
        if candidate.exists() and candidate.is_file():
            return candidate

    # Fallback to any non-temporary DOCX
    docx_files = [
        f for f in template_dir.glob("*.docx") if not f.name.startswith("~$")
    ]
    if docx_files:
        return docx_files[0]

    return None


def is_template_available(template_dir: Path) -> bool:
    """Check if a reference DOCX template file exists in the directory."""
    return find_template_file(template_dir) is not None


def get_quotation_pad(
    procurement_type: str,
    subtype: str,
    variant: int,
    base_dir: Optional[Path] = None,
) -> Optional[Path]:
    """
    Resolve specific supplier quotation blank pad (e.g. Q-1.docx, Q-2.docx, Q-3.docx)
    for the given procurement type, subtype, and variant (1, 2, 3).
    """
    tpl_dir = get_quotation_template(procurement_type, subtype, base_dir=base_dir)
    if not tpl_dir.exists():
        return None
    preferred_names = [
        f"Q-{variant}.docx",
        f"Q{variant}.docx",
        f"q-{variant}.docx",
        f"q{variant}.docx",
        f"Q-{variant}.doc",
    ]
    return find_template_file(tpl_dir, preferred_names=preferred_names)

