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
from src.core.personnel_manager import (
    get_default_bazar_committee_personnel,
    get_personnel_by_name,
)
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

DEPT_BN_MAP: Dict[str, str] = {
    "MMD-1": "যাসবি-১",
    "MMD-2": "যাসবি-২",
    "EMD-1": "বৈসবি-১",
    "EMD-2": "বৈসবি-২",
    "KHS": "কপাবিকে",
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


# Exact run specifications for the 8 Bazar Committee members from official references / random.docx
BAZAR_MEMBER_SPECS: Dict[str, Dict[str, Any]] = {
    "Md. Koysul Bari": {
        "p0_runs": [("Rbve ‡gvt Kqmyj evix", "SutonnyMJ")],
        "p1_runs": [("wbe©vnx cÖ‡KŠkjx, hvmwe-1, Kcvwe‡K, weD‡ev, KvßvB|", "SutonnyMJ")],
        "bottom_runs": [
            ("Rbve ‡gvt Kqmyj evix, wbe©vnx cÖ‡KŠkjx, hvmwe-1, Kcvwe‡K, weD‡ev, KvßvB|", "SutonnyMJ")
        ],
    },
    "Md. Rezaul Karim": {
        "p0_runs": [("Rbve ", "SutonnyMJ"), ("মোঃ রেজাউল করিম", "Nikosh")],
        "p1_runs": [("mnKvix cÖ‡KŠkjx, ", "SutonnyMJ"), ("বৈসবি-২", "Nikosh"), (", Kcvwe‡K,weD‡ev, KvßvB|", "SutonnyMJ")],
        "bottom_runs": [
            ("Rbve ", "SutonnyMJ"),
            ("মোঃ রেজাউল করিম", "Nikosh"),
            (", mnKvix cÖ‡KŠkjx, ", "SutonnyMJ"),
            ("বৈসবি-২", "Nikosh"),
            (", Kcvwe‡K,weD‡ev, KvßvB|", "SutonnyMJ"),
        ],
    },
    "Md. Kamrul Hasan": {
        "p0_runs": [("Rbve ", "SutonnyMJ"), ("মোঃ কামরুল হাসান", "Nikosh")],
        "p1_runs": [("mnKvix cÖ‡KŠkjx, ", "SutonnyMJ"), ("বৈসবি-১", "Nikosh"), (", Kcvwe‡K,weD‡ev, KvßvB|", "SutonnyMJ")],
        "bottom_runs": [
            ("Rbve ", "SutonnyMJ"),
            ("মোঃ কামরুল হাসান", "Nikosh"),
            (", mnKvix cÖ‡KŠkjx, ", "SutonnyMJ"),
            ("বৈসবি-১", "Nikosh"),
            (", Kcvwe‡K,weD‡ev, KvßvB|", "SutonnyMJ"),
        ],
    },
    "Md. Arkiarem Chowdhury Emon": {
        "p0_runs": [("Rbve †gvnv¤§` GiwKqv‡ig †PŠayix Bgb", "SutonnyMJ")],
        "p1_runs": [("mnKvix cÖ‡KŠkjx, hvmwe-1, Kcvwe‡K, weD‡ev, KvßvB|", "SutonnyMJ")],
        "bottom_runs": [
            ("Rbve †gvnv¤§` GiwKqv‡ig †PŠayix Bgb, mnKvix cÖ‡KŠkjx, hvmwe-1, Kcvwe‡K, weD‡ev, KvßvB|", "SutonnyMJ")
        ],
    },
    "Tareque Ahmed": {
        "p0_runs": [("জনাব তারেক আহমেদ", "Nikosh")],
        "p1_runs": [("সহকারী প্রকৌশলী, যাসবি-২, কপাবিকে,বিউবো, কাপ্তাই।", "Nikosh")],
        "bottom_runs": [
            ("জনাব তারেক আহমেদ, সহকারী প্রকৌশলী, যাসবি-২, কপাবিকে,বিউবো, কাপ্তাই।", "Nikosh")
        ],
    },
    "Abhijit Chandra Paul": {
        "p0_runs": [("জনাব অভিজিৎ চন্দ্র পাল", "Nikosh")],
        "p1_runs": [("উপ-বিভাগীয় প্রকৌশলী, বৈসবি-২, কপাবিকে, বিউবো, কাপ্তাই।", "Nikosh")],
        "bottom_runs": [
            ("জনাব অভিজিৎ চন্দ্র পাল, উপ-বিভাগীয় প্রকৌশলী, বৈসবি-২, কপাবিকে, বিউবো, কাপ্তাই।", "Nikosh")
        ],
    },
    "Gazi Md. Enayet Ullah": {
        "p0_runs": [("জনাব গাজী মোঃ এনায়েত উল্লাহ", "Nikosh")],
        "p1_runs": [("সহকারী পরিচালক (হিসাব), আহিদ, বিউবো, কাপ্তাই।", "Nikosh")],
        "bottom_runs": [
            ("জনাব গাজী মোঃ এনায়েত উল্লাহ, সহকারী পরিচালক (হিসাব), আহিদ, বিউবো, কাপ্তাই।", "Nikosh")
        ],
    },
    "Mohammed Ahsan Habib Chowdhury": {
        "p0_runs": [("জনাব মোহাম্মদ আহসান হাবীব চৌধুরী", "Nikosh")],
        "p1_runs": [("সহকারী প্রকৌশলী, বৈসবি-১, কপাবিকে, বিউবো, কাপ্তাই।", "Nikosh")],
        "bottom_runs": [
            ("জনাব মোহাম্মদ আহসান হাবীব চৌধুরী, সহকারী প্রকৌশলী, বৈসবি-১, কপাবিকে, বিউবো, কাপ্তাই।", "Nikosh")
        ],
    },
}


def get_member_bazar_spec(member: Optional[PersonnelMember]) -> Dict[str, Any]:
    """Retrieve run specifications for a committee member with robust fallbacks."""
    if not member:
        return {
            "p0_runs": [("", "Nikosh")],
            "p1_runs": [("", "Nikosh")],
            "bottom_runs": [("", "Nikosh")],
        }

    # 1. Direct match on name_en
    if member.name_en in BAZAR_MEMBER_SPECS:
        return BAZAR_MEMBER_SPECS[member.name_en]

    # 2. Match on name_bn
    if member.name_bn:
        clean_bn = member.name_bn.replace("জনাব", "").strip()
        for en_key, spec in BAZAR_MEMBER_SPECS.items():
            if en_key in member.name_en:
                return spec

    # 3. Dynamic fallback using clean Nikosh typography
    name_bn = member.name_bn or member.name_en
    if not name_bn.startswith("জনাব"):
        name_bn = f"জনাব {name_bn}"
    desig_bn = member.designation_bn or member.designation_en
    dept_bn = DEPT_BN_MAP.get(member.department, member.department)
    desig_line = f"{desig_bn}, {dept_bn}, কপাবিকে, বিউবো, কাপ্তাই।"
    return {
        "p0_runs": [(name_bn, "Nikosh")],
        "p1_runs": [(desig_line, "Nikosh")],
        "bottom_runs": [(f"{name_bn}, {desig_line}", "Nikosh")],
    }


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
                # Robust title replacement between prefix ('এর' / 'আওতাধীন') and suffix ('ক্র' / 'ক্রয়ের')
                start_idx = -1
                end_idx = -1
                for i, r in enumerate(p.runs):
                    if "আওতাধীন" in r.text:
                        start_idx = i + 1
                    elif "এর" in r.text and i < 15 and start_idx == -1:
                        start_idx = i + 1
                    if start_idx != -1 and ("ক্র" in r.text or "ক্রয়ের" in r.text) and i >= start_idx:
                        end_idx = i
                        break

                if start_idx != -1 and end_idx != -1:
                    p.runs[start_idx].text = f" “{scope_title}” "
                    p.runs[start_idx].font.name = "Times New Roman"
                    for j in range(start_idx + 1, end_idx):
                        p.runs[j].text = ""
                else:
                    # Fallback for unexpected run arrangements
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

        # Resolve 4 committee personnel
        personnel = record.bazar_committee_personnel or get_default_bazar_committee_personnel()
        convener = personnel.president or get_personnel_by_name("Md. Koysul Bari")
        m1 = personnel.member_1 or (personnel.members[1] if len(personnel.members) > 1 else None) or get_personnel_by_name("Md. Rezaul Karim")
        m2 = personnel.member_2 or (personnel.members[2] if len(personnel.members) > 2 else None) or get_personnel_by_name("Md. Kamrul Hasan")
        sec = personnel.member_secretary or (personnel.members[3] if len(personnel.members) > 3 else None) or get_personnel_by_name("Md. Arkiarem Chowdhury Emon")

        # 2. Update Committee Table 0 (4 Members)
        if len(doc.tables) > 0:
            tbl = doc.tables[0]
            ordered_members = [convener, m1, m2, sec]
            for idx, m in enumerate(ordered_members, start=1):
                if idx < len(tbl.rows) and m:
                    cell = tbl.rows[idx].cells[1]
                    spec = get_member_bazar_spec(m)

                    p0 = cell.paragraphs[0]
                    p0.text = ""
                    for extra_p in cell.paragraphs[1:]:
                        p_elem = extra_p._p
                        p_elem.getparent().remove(p_elem)

                    for txt, font in spec["p0_runs"]:
                        r = p0.add_run(txt)
                        r.font.name = font
                        r.font.size = Pt(11.0)

                    p1 = cell.add_paragraph()
                    for txt, font in spec["p1_runs"]:
                        r = p1.add_run(txt)
                        r.font.name = font
                        r.font.size = Pt(11.0)

        # 3. Update Convener signature blocks (Table 1 and Table 2)
        # Preserve authentic reference signature blocks when default convener is unchanged
        if convener and convener.name_en != "Md. Koysul Bari":
            if len(doc.tables) > 1 and len(doc.tables[1].rows) > 0:
                cell1 = doc.tables[1].rows[0].cells[0]
                id_str = f"আইডি নং: {convener.employee_id}\n" if convener.employee_id else ""
                dept_full = DEPT_BN_MAP.get(convener.department, convener.department)
                name_bn = convener.name_bn or convener.name_en
                desig_bn = convener.designation_bn or convener.designation_en
                cell1.text = f"\n({name_bn})\n{id_str}{desig_bn}\n{dept_full}\nকপাবিকে,বিউবো, কাপ্তাই।"
                for p_cell in cell1.paragraphs:
                    for r_cell in p_cell.runs:
                        r_cell.font.name = "Nikosh"
                        r_cell.font.size = Pt(11.0)

            if len(doc.tables) > 2 and len(doc.tables[2].rows) > 0:
                cell2 = doc.tables[2].rows[0].cells[0]
                dept_full = DEPT_BN_MAP.get(convener.department, convener.department)
                desig_bn = convener.designation_bn or convener.designation_en
                cell2.text = f"\n\n{desig_bn}\n{dept_full}\nকপাবিকে,বিউবো, কাপ্তাই।"
                for p_cell in cell2.paragraphs:
                    for r_cell in p_cell.runs:
                        r_cell.font.name = "Nikosh"
                        r_cell.font.size = Pt(11.0)

        # 4. Update Bottom Section (Distribution list / অনুলিপি)
        in_copy = False
        for p in doc.paragraphs:
            txt = p.text
            if "Abywjwc" in txt or "অনুলিপি" in txt:
                in_copy = True
                continue
            if in_copy:
                if ("2|" in txt or "২|" in txt) and m1:
                    spec1 = get_member_bazar_spec(m1)
                    p.text = ""
                    r_pre = p.add_run("           ২| ")
                    r_pre.font.name = spec1["bottom_runs"][0][1]
                    for r_txt, r_font in spec1["bottom_runs"]:
                        r = p.add_run(r_txt)
                        r.font.name = r_font
                        r.font.size = Pt(11.0)
                elif ("3|" in txt or "৩|" in txt) and m2:
                    spec2 = get_member_bazar_spec(m2)
                    p.text = ""
                    r_pre = p.add_run("          ৩| ")
                    r_pre.font.name = spec2["bottom_runs"][0][1]
                    for r_txt, r_font in spec2["bottom_runs"]:
                        r = p.add_run(r_txt)
                        r.font.name = r_font
                        r.font.size = Pt(11.0)
                elif ("4|" in txt or "৪|" in txt) and sec:
                    spec_sec = get_member_bazar_spec(sec)
                    p.text = ""
                    r_pre = p.add_run("            ৪| ")
                    r_pre.font.name = spec_sec["bottom_runs"][0][1]
                    for r_txt, r_font in spec_sec["bottom_runs"]:
                        r = p.add_run(r_txt)
                        r.font.name = r_font
                        r.font.size = Pt(11.0)

        # 5. Clean up legacy space-named file if present to guarantee zero duplicates
        legacy_file = output_path.parent / "Bazar Committee Order.docx"
        if legacy_file.exists() and legacy_file.resolve() != output_path.resolve():
            try:
                legacy_file.unlink()
            except Exception:
                pass

        doc.save(str(output_path))
        return output_path
