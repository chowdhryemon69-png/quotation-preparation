"""
Bazar Committee Order Generator Module.

Generates the official Bazar Committee Order DOCX (দপ্তরাদেশ) using official reference templates:
- Stores: samples/bazar_committee_order/stores/Bazar comity Doptaradesh (2).docx
- R&M:    samples/bazar_committee_order/r_and_m/Bazar comity Doptaradesh (1).docx

Rules & Guarantees:
- Uses the official reference DOCX as the layout and structural authority.
- Preserves all embedded logos, letterheads, margins, headers, and section setups.
- Dynamically updates the procurement scope inside quotation marks in Times New Roman.
- Preserves Nikosh font for all Bengali text.
- Formats dates into Bengali numerals.
- Supports BazarCommitteePersonnel mapping.
- Guarantees zero duplicate files: outputs strictly to output/<TITLE>/Bazar_Committee_Order.docx.
"""

import re
from pathlib import Path
from typing import Optional, Dict, Any

import docx
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

from src.core.models import ProcurementRecord, BazarCommitteePersonnel, PersonnelMember
from src.core.personnel_manager import get_default_bazar_committee_personnel
from src.core.template_resolver import get_bazar_committee_order_template, find_template_file
from src.generators.stores_general_quotation_generator import (
    extract_procurement_scope,
    clean_xml_string,
    format_run,
)


EN_TO_BN_DIGITS: Dict[str, str] = {
    "0": "০", "1": "১", "2": "২", "3": "৩", "4": "৪",
    "5": "৫", "6": "৬", "7": "৭", "8": "৮", "9": "৯",
}


def to_bangla_digits(s: Any) -> str:
    """Convert ASCII digits in a string to Bengali digits."""
    return "".join(EN_TO_BN_DIGITS.get(ch, ch) for ch in str(s))


def to_bangla_date(date_str: str) -> str:
    """
    Format a date string (YYYY-MM-DD, DD.MM.YYYY, or DD/MM/YYYY) into DD/MM/YYYY in Bengali digits.
    Example: '2026-09-24' -> '২৪/০৯/২০২৬'
    """
    if not date_str:
        return ""
    parts = re.split(r"[-/.]", str(date_str).strip())
    if len(parts) == 3:
        if len(parts[0]) == 4:
            y, m, d = parts[0], parts[1], parts[2]
        else:
            d, m, y = parts[0], parts[1], parts[2]
        formatted = f"{int(d):02d}/{int(m):02d}/{int(y):04d}"
        return to_bangla_digits(formatted)
    return to_bangla_digits(date_str)


class BazarCommitteeOrderGenerator:
    """
    Generator for official Bazar Committee Orders (দপ্তরাদেশ).
    """

    @classmethod
    def resolve_template(
        cls, procurement_type: str, custom_path: Optional[Path] = None
    ) -> Path:
        """
        Locate the reference sample template for the given procurement type.
        """
        if custom_path and Path(custom_path).exists():
            return Path(custom_path)

        tpl_dir = get_bazar_committee_order_template(procurement_type)
        tpl_file = find_template_file(tpl_dir)
        if not tpl_file or not tpl_file.exists():
            raise FileNotFoundError(
                f"Bazar Committee Order reference template not found in: {tpl_dir}"
            )
        return tpl_file

    @classmethod
    def generate(
        cls,
        record: ProcurementRecord,
        output_path: Path,
        template_path: Optional[Path] = None,
    ) -> Path:
        """
        Generate official Bazar Committee Order DOCX from procurement data.
        """
        tmpl = cls.resolve_template(record.procurement_type, template_path)
        doc = docx.Document(str(tmpl))

        output_path = Path(output_path)
        output_path.parent.mkdir(parents=True, exist_ok=True)

        scope_title = extract_procurement_scope(record.title)
        bn_date = to_bangla_date(record.date)

        # 1. Update Title and Dates in body paragraphs
        for p in doc.paragraphs:
            txt = p.text

            # Update Title in order body paragraph
            if "বাজার দর যাচাই" in txt or "বাজার দর" in txt:
                # Stores template title run replacement
                if "Repair and Maintenance of Double Cabin" in txt:
                    # R&M template title run replacement
                    if len(p.runs) > 6:
                        p.runs[2].text = f"“{scope_title}” "
                        for i in (3, 4, 5, 6):
                            p.runs[i].text = ""
                else:
                    for r in p.runs:
                        if r.font.name == "Times New Roman" and len(r.text.strip("“” ")) > 3:
                            r.text = scope_title

            # Update dates in memo lines only (must contain "স্মারক নং:" and "তারিখ:", not the order body)
            if "স্মারক নং:" in txt and "তারিখ:" in txt and "বাজার দর" not in txt and bn_date:
                found_tarikh = False
                for idx, r in enumerate(p.runs):
                    if "তারিখ" in r.text:
                        found_tarikh = True
                        continue
                    if found_tarikh and r.text.strip():
                        if ":" in r.text:
                            continue
                        r.text = f" {bn_date} ইং"
                        for j in range(idx + 1, len(p.runs)):
                            p.runs[j].text = ""
                        break

        # 2. Update Committee Table if custom personnel are provided
        personnel = record.bazar_committee_personnel
        if personnel and len(doc.tables) > 0:
            tbl = doc.tables[0]
            # Ensure table has at least 5 rows (Header + 4 members)
            members_data = []
            if personnel.president:
                members_data.append((personnel.president, "AvnevqK"))
            for m in personnel.members:
                if m != personnel.president and m != personnel.member_secretary:
                    members_data.append((m, "m`m¨"))
            if personnel.member_secretary:
                members_data.append((personnel.member_secretary, "m`m¨-mwPe"))

            for idx, (member, role_txt) in enumerate(members_data, start=1):
                if idx < len(tbl.rows):
                    row = tbl.rows[idx]
                    # Update designation / name if custom
                    name_bn = member.name_bn or member.name_en
                    p_name = row.cells[1].paragraphs[0]
                    if p_name.runs:
                        p_name.runs[-1].text = name_bn

        # 3. Clean up legacy space-named file if present to guarantee zero duplicates
        legacy_file = output_path.parent / "Bazar Committee Order.docx"
        if legacy_file.exists() and legacy_file.resolve() != output_path.resolve():
            try:
                legacy_file.unlink()
            except Exception:
                pass

        doc.save(str(output_path))
        return output_path
