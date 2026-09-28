"""
Centralized CSV Generator Module for e-GP Tender Preparation.

Generates e-GP upload CSV files from the current Estimate item data:
1. Stores Procurement Type:
   - eGP_Technical_Specification.csv:
     Columns: Item No., Description of Item, Technical Specification
   - eGP_Price_Schedule_of_Goods.csv:
     Columns: Item No., Description of Item, Unit of Measurement, Quantity

2. R&M Procurement Type:
   - eGP_BOQ.csv:
     Columns: Item No., Description of Item, Technical Specification, Unit of Measurement, Quantity

Invariants & Safeguards:
- Strictly derived from Estimate items (ProcurementRecord.items).
- Absolutely NO quotation pricing (Q1/Q2/Q3 rates).
- Absolutely NO Unit Rate, Cost, VAT, AIT, Tax, Profit, Overhead/Establishment, or Grand Total.
- Deterministic output.
- UTF-8 with BOM encoding ('utf-8-sig') for native compatibility with Microsoft Excel on Windows and Bangla text.
- Overwrites existing CSV files cleanly without creating duplicate or numbered files.
"""

import csv
from pathlib import Path
from decimal import Decimal
from typing import List, Dict, Union

from src.core.models import ProcurementItem, ProcurementRecord


# Standard e-GP CSV Filenames
EGP_TECH_SPEC_FILENAME = "eGP_Technical_Specification.csv"
EGP_PRICE_SCHEDULE_FILENAME = "eGP_Price_Schedule_of_Goods.csv"
EGP_BOQ_FILENAME = "eGP_BOQ.csv"

# Default values matching official e-GP Stores tables
DEFAULT_INSPECTION_TESTS = "Visual"
DEFAULT_POINT_OF_COMPLETION = "PM Ware House, KHS, BPDB, Kaptai"
DEFAULT_COMPLETION_PERIOD_DAYS = "25"

# Centralized Schemas for e-GP CSV Generation
# Matches e-GP portal Technical Specification and Price & Delivery Schedule tables
EGP_TECH_SPEC_HEADERS: List[str] = [
    "Item No.",
    "Name of Goods",
    "Detailed Technical Specification and Standards required",
    "Inspection and/or tests required and test place",
]

EGP_PRICE_SCHEDULE_HEADERS: List[str] = [
    "Item No.",
    "Description of Item",
    "Measurement Unit",
    "Quantity",
    "Point of Completion",
    "Completion Period (in days)",
]

EGP_BOQ_HEADERS: List[str] = [
    "Item No.",
    "Description of Item",
    "Technical Specification",
    "Unit of Measurement",
    "Quantity",
]


def format_quantity(qty: Union[Decimal, float, int]) -> str:
    """Format quantity cleanly without unwanted trailing zeros or exponent notation."""
    dec = Decimal(str(qty))
    if dec == dec.to_integral():
        return str(int(dec))
    return f"{dec:f}".rstrip("0").rstrip(".")


def generate_tech_spec_csv(
    items: List[ProcurementItem],
    output_path: Path,
    inspection_tests: str = DEFAULT_INSPECTION_TESTS,
) -> Path:
    """
    Generate the e-GP Technical Specification CSV.
    Matches e-GP Technical Specification Form:
    Item No. | Name of Goods | Detailed Technical Specification and Standards required | Inspection and/or tests required and test place
    Contains no rates, costs, or markups.
    """
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with open(output_path, mode="w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(EGP_TECH_SPEC_HEADERS)
        for item in items:
            writer.writerow([
                str(item.serial_no),
                item.description.strip(),
                (item.specification or "").strip(),
                inspection_tests,
            ])
    return output_path


def generate_price_schedule_csv(
    items: List[ProcurementItem],
    output_path: Path,
    point_of_completion: str = DEFAULT_POINT_OF_COMPLETION,
    completion_period_days: Union[str, int] = DEFAULT_COMPLETION_PERIOD_DAYS,
) -> Path:
    """
    Generate the e-GP Price and Delivery Schedule of Goods CSV.
    Matches e-GP Price Schedule Form:
    Item No. | Description of Item | Measurement Unit | Quantity | Point of Completion | Completion Period (in days)
    The bidder/tenderer will quote their prices; this CSV deliberately omits all rates and totals.
    """
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with open(output_path, mode="w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(EGP_PRICE_SCHEDULE_HEADERS)
        for item in items:
            spec = (item.specification or "").strip()
            desc = item.description.strip()
            combined_desc = f"{desc}({spec})" if spec else desc
            writer.writerow([
                str(item.serial_no),
                combined_desc,
                item.unit.strip(),
                format_quantity(item.quantity),
                point_of_completion,
                str(completion_period_days),
            ])
    return output_path


def generate_boq_csv(items: List[ProcurementItem], output_path: Path) -> Path:
    """
    Generate the e-GP BOQ CSV for R&M procurement.
    Contains Item No., Description, Technical Specification, Unit of Measurement, and Quantity.
    Does not contain estimate rates, totals, VAT, AIT, profit, or overhead.
    """
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with open(output_path, mode="w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(EGP_BOQ_HEADERS)
        for item in items:
            writer.writerow([
                str(item.serial_no),
                item.description.strip(),
                (item.specification or "").strip(),
                item.unit.strip(),
                format_quantity(item.quantity),
            ])
    return output_path


def generate_csv_files(record: ProcurementRecord, output_dir: Path) -> Dict[str, Path]:
    """
    Generate all required e-GP CSV files according to procurement type.

    - For Stores:
        eGP_Technical_Specification.csv
        eGP_Price_Schedule_of_Goods.csv
    - For R&M:
        eGP_BOQ.csv

    Returns a dict mapping key names to generated Path objects.
    """
    output_dir.mkdir(parents=True, exist_ok=True)
    ptype = (record.procurement_type or "").strip().lower()

    generated: Dict[str, Path] = {}

    if "stores" in ptype or "store" in ptype:
        tech_path = output_dir / EGP_TECH_SPEC_FILENAME
        price_path = output_dir / EGP_PRICE_SCHEDULE_FILENAME

        inspection = (
            record.metadata.get("inspection_tests")
            or DEFAULT_INSPECTION_TESTS
        )
        point_comp = (
            record.metadata.get("point_of_completion")
            or DEFAULT_POINT_OF_COMPLETION
        )
        period_days = (
            record.metadata.get("completion_period_days")
            or DEFAULT_COMPLETION_PERIOD_DAYS
        )

        generate_tech_spec_csv(record.items, tech_path, inspection_tests=inspection)
        generate_price_schedule_csv(
            record.items,
            price_path,
            point_of_completion=point_comp,
            completion_period_days=period_days,
        )
        generated["tech_spec"] = tech_path
        generated["price_schedule"] = price_path
    else:
        # Default for R&M and other work packages
        boq_path = output_dir / EGP_BOQ_FILENAME
        generate_boq_csv(record.items, boq_path)
        generated["boq"] = boq_path

    return generated
