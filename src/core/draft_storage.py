"""
Draft Storage Module for Procurement Records.

Provides robust local persistence for draft procurement entries in JSON format.
Ensures:
1. Versioned, extensible JSON schema.
2. Line-item preservation (serial, description, specification, unit, quantity, rate).
3. Non-authoritative total regeneration (totals are recalculated upon load).
4. Safe error handling (invalid JSON or schema errors leave in-memory data untouched).
"""

import json
from pathlib import Path
from decimal import Decimal, InvalidOperation
from typing import Dict, Any, List, Tuple, Optional, Union

from src.core.models import (
    ProcurementItem,
    ProcurementRecord,
    PersonnelMember,
    EstimatePersonnel,
    BazarCommitteePersonnel,
)
from src.core.categories import is_valid_procurement_type, is_valid_procurement_subtype

DRAFTS_DIR = Path("D:/Quotation Preparation/data/drafts")
CURRENT_DRAFT_VERSION = 1


def ensure_drafts_dir(directory: Optional[Path] = None) -> Path:
    """Ensure the target drafts directory exists and return its path."""
    target = directory or DRAFTS_DIR
    target.mkdir(parents=True, exist_ok=True)
    return target


def validate_draft_dict(data: Any) -> Tuple[bool, List[str]]:
    """
    Validate that an in-memory dictionary conforms to the draft schema.
    Returns: (is_valid, list_of_errors)
    """
    errors = []
    if not isinstance(data, dict):
        return False, ["Draft content must be a JSON object."]

    version = data.get("version", 1)
    if not isinstance(version, int) or version < 1:
        errors.append("Invalid or missing draft version.")

    date_val = data.get("date")
    if not date_val or not isinstance(date_val, str) or not date_val.strip():
        errors.append("Draft is missing a valid 'date' field.")

    title_val = data.get("title")
    if not title_val or not isinstance(title_val, str) or not title_val.strip():
        errors.append("Draft is missing a valid 'title' field.")

    ptype = data.get("procurement_type")
    if not ptype or not isinstance(ptype, str) or not ptype.strip():
        errors.append("Draft is missing a valid 'procurement_type' field.")

    items_data = data.get("items")
    if items_data is None or not isinstance(items_data, list):
        errors.append("Draft is missing an 'items' list.")
    else:
        for idx, item in enumerate(items_data, start=1):
            if not isinstance(item, dict):
                errors.append(f"Item #{idx} is not a valid object.")
                continue

            desc = item.get("description")
            if not desc or not str(desc).strip():
                errors.append(f"Item #{idx} is missing a description.")

            qty_raw = item.get("quantity")
            try:
                qty_dec = Decimal(str(qty_raw).replace(",", ""))
                if qty_dec <= Decimal("0"):
                    errors.append(f"Item #{idx} has non-positive quantity: {qty_raw}")
            except (InvalidOperation, ValueError, TypeError):
                errors.append(f"Item #{idx} has invalid numeric quantity: {qty_raw}")

            rate_raw = item.get("unit_rate", item.get("base_rate", 0))
            try:
                rate_dec = Decimal(str(rate_raw).replace(",", ""))
                if rate_dec < Decimal("0"):
                    errors.append(f"Item #{idx} has negative rate: {rate_raw}")
            except (InvalidOperation, ValueError, TypeError):
                errors.append(f"Item #{idx} has invalid numeric rate: {rate_raw}")

    return len(errors) == 0, errors


def procurement_record_to_draft_dict(record: ProcurementRecord) -> Dict[str, Any]:
    """Serialize a ProcurementRecord into a versioned draft dictionary."""
    items_list = []
    for item in record.items:
        items_list.append({
            "serial_no": item.serial_no,
            "description": item.description,
            "specification": item.specification or "",
            "unit": item.unit,
            "quantity": str(item.quantity),
            "unit_rate": str(item.base_rate),
        })

    draft_dict = {
        "version": CURRENT_DRAFT_VERSION,
        "date": record.date,
        "title": record.title,
        "procurement_type": record.procurement_type,
        "procurement_subtype": record.procurement_subtype,
        "items": items_list,
        "metadata": record.metadata or {},
    }
    if record.estimate_personnel is not None:
        draft_dict["estimate_personnel"] = record.estimate_personnel.model_dump()
    if record.bazar_committee_personnel is not None:
        draft_dict["bazar_committee_personnel"] = record.bazar_committee_personnel.model_dump()

    return draft_dict


def draft_dict_to_procurement_record(data: Dict[str, Any]) -> ProcurementRecord:
    """Deserialize a draft dictionary into a validated ProcurementRecord."""
    is_valid, errors = validate_draft_dict(data)
    if not is_valid:
        raise ValueError(f"Invalid draft schema: {'; '.join(errors)}")

    items = []
    for idx, raw_item in enumerate(data.get("items", []), start=1):
        sl = raw_item.get("serial_no", idx)
        desc = str(raw_item.get("description", "")).strip()
        spec = str(raw_item.get("specification", "")).strip()
        unit = str(raw_item.get("unit", "Nos")).strip() or "Nos"

        qty_str = str(raw_item.get("quantity", "1")).replace(",", "").strip()
        rate_str = str(raw_item.get("unit_rate", raw_item.get("base_rate", "0"))).replace(",", "").strip()

        qty_dec = Decimal(qty_str) if qty_str else Decimal("1")
        rate_dec = Decimal(rate_str) if rate_str else Decimal("0")

        items.append(
            ProcurementItem(
                serial_no=int(sl),
                description=desc,
                specification=spec,
                quantity=qty_dec,
                unit=unit,
                base_rate=rate_dec,
            )
        )

    estimate_pers = None
    if "estimate_personnel" in data and isinstance(data["estimate_personnel"], dict):
        try:
            estimate_pers = EstimatePersonnel.model_validate(data["estimate_personnel"])
        except Exception:
            estimate_pers = None

    bazar_pers = None
    if "bazar_committee_personnel" in data and isinstance(data["bazar_committee_personnel"], dict):
        try:
            bazar_pers = BazarCommitteePersonnel.model_validate(data["bazar_committee_personnel"])
        except Exception:
            bazar_pers = None

    return ProcurementRecord(
        date=str(data.get("date", "")).strip(),
        title=str(data.get("title", "")).strip(),
        procurement_type=str(data.get("procurement_type", "Stores")).strip(),
        procurement_subtype=str(data.get("procurement_subtype", "General")).strip(),
        items=items,
        estimate_personnel=estimate_pers,
        bazar_committee_personnel=bazar_pers,
        metadata=data.get("metadata", {}),
    )


def save_draft(record: ProcurementRecord, file_path: Union[str, Path]) -> Path:
    """
    Save a ProcurementRecord to a JSON file.
    Automatically creates any missing parent directories.
    """
    target_path = Path(file_path)
    target_path.parent.mkdir(parents=True, exist_ok=True)

    draft_dict = procurement_record_to_draft_dict(record)
    with open(target_path, "w", encoding="utf-8") as f:
        json.dump(draft_dict, f, indent=2, ensure_ascii=False)

    return target_path


def load_draft(file_path: Union[str, Path]) -> ProcurementRecord:
    """
    Load and parse a draft JSON file into a ProcurementRecord.
    Raises ValueError or FileNotFoundError if file is invalid or missing.
    """
    target_path = Path(file_path)
    if not target_path.exists():
        raise FileNotFoundError(f"Draft file not found: {target_path}")

    with open(target_path, "r", encoding="utf-8") as f:
        try:
            data = json.load(f)
        except json.JSONDecodeError as e:
            raise ValueError(f"Corrupt or malformed JSON draft: {e}")

    return draft_dict_to_procurement_record(data)
