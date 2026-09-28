"""
Stores Estimate Generator Module.
Generates official Stores Cost Estimate DOCX using reference template:
    samples/estimate/stores/estimate.docx

Features:
- Preserves Legal portrait page setup (8.5 x 14.0 in), 1.0 inch margins, headers/footers.
- Updates Subject (Paragraph 0) cleanly in Times New Roman 12pt Bold.
- Dynamically scales item table (Table 0) for any item count.
- Populates 7 columns: Sl. No, Item, Technical Specification, Unit, Qty., Unit Rate, Cost (BDT).
- Populates 4 Summary rows:
    1. Total
    2. Contractor's profit (10%) + Overhead cost (2%) + AIT (5%)
    3. VAT (10% on Grand Total)
    4. Grand Total
- Formats amounts using South Asian / Bangladeshi comma notation.
- Updates Amount in Words (Paragraph 2) in English words.
- Preserves Specification and Estimate Committee table (Table 1) and Approval table (Table 2).
"""

import copy
import re
from pathlib import Path
from decimal import Decimal
from typing import Optional, Any, Dict

import docx
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

from src.core.models import ProcurementItem, ProcurementRecord, EstimateSummary, PersonnelMember
from src.core.calculator import calculate_estimate
from src.core.english_words import amount_to_english_words
from src.core.template_resolver import (
    resolve_template_directory,
    find_template_file,
    get_estimate_template,
)


DEFAULT_STORES_ESTIMATE_TEMPLATE = Path("D:/Quotation Preparation/samples/estimate/stores/estimate.docx")


def clean_xml_string(s: Any) -> str:
    """Sanitize strings to ensure strict XML 1.0 character validity."""
    if not s:
        return ""
    return re.sub(r"[^\x09\x0A\x0D\x20-\uD7FF\uE000-\uFFFD]", "", str(s))


def format_bdt_amount(amount: Decimal) -> str:
    """
    Format decimal amount in South Asian / Bangladeshi comma notation (e.g. 2,04,903 or 19,656).
    """
    rounded = int(round(amount))
    s = str(rounded)
    if len(s) <= 3:
        return s
    last3 = s[-3:]
    rem = s[:-3]
    groups = []
    while len(rem) > 2:
        groups.append(rem[-2:])
        rem = rem[:-2]
    if rem:
        groups.append(rem)
    return ",".join(reversed(groups)) + "," + last3


def format_run(
    run,
    font_name: str = "Times New Roman",
    size_pt: float = 10.5,
    bold: bool = False,
    italic: bool = False,
):
    """Apply font family, size, boldness, and font XML attributes to a run."""
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    rPr = run._r.get_or_add_rPr()
    rFonts = parse_xml(
        f'<w:rFonts {nsdecls("w")} w:ascii="{font_name}" w:hAnsi="{font_name}" w:cs="{font_name}"/>'
    )
    rPr.append(rFonts)


def set_cell_clean_text(
    cell,
    text: str,
    font_name: str = "Times New Roman",
    size_pt: float = 10.5,
    bold: bool = False,
    align=WD_ALIGN_PARAGRAPH.CENTER,
):
    """
    Set clean single-paragraph text into a cell, removing any stale extra paragraphs from templates.
    """
    for p in cell.paragraphs[1:]:
        cell._tc.remove(p._p)
    p0 = cell.paragraphs[0]
    p0.text = ""
    p0.alignment = align
    p0.paragraph_format.space_before = Pt(0)
    p0.paragraph_format.space_after = Pt(0)
    p0.paragraph_format.line_spacing = 1.0
    r = p0.add_run(clean_xml_string(text))
    format_run(r, font_name=font_name, size_pt=size_pt, bold=bold)


def set_cell_multiline_text(
    cell,
    text: str,
    font_name: str = "Times New Roman",
    size_pt: float = 10.5,
    bold: bool = False,
    align=WD_ALIGN_PARAGRAPH.LEFT,
):
    """
    Set multi-line text into a cell, splitting on newlines and preserving single spacing.
    """
    for p in cell.paragraphs[1:]:
        cell._tc.remove(p._p)
    lines = text.split("\n") if text else [""]
    for l_idx, line in enumerate(lines):
        p = cell.paragraphs[0] if l_idx == 0 else cell.add_paragraph()
        p.text = ""
        p.alignment = align
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.0
        r = p.add_run(clean_xml_string(line.strip()))
        format_run(r, font_name=font_name, size_pt=size_pt, bold=bold)


# Member specifications strictly following samples/estimate/committee member.docx
ESTIMATE_MEMBER_SPECS: Dict[str, Dict[str, Any]] = {
    "Md. Koysul Bari": {
        "employee_id": "1-01948",
        "designation": "Executive Engineer",
        "department": "MMD-1",
        "table1_desig_dept": "Executive Engineer\nMMD-1",
        "office": "KHS, BPDB, Kaptai",
    },
    "Md. Rezaul Karim": {
        "employee_id": "1-02579",
        "designation": "Assistant Engineer",
        "department": "EMD-2",
        "table1_desig_dept": "Assistant Engineer\n   EMD-2",
        "office": "KHS, BPDB, Kaptai",
    },
    "Md. Kamrul Hasan": {
        "employee_id": "1-02678",
        "designation": "Assistant Engineer",
        "department": "EMD-1",
        "table1_desig_dept": "Assistant Engineer\n   EMD-1",
        "office": "KHS, BPDB, Kaptai",
    },
    "Md. Arkiarem Chowdhury Emon": {
        "employee_id": "1-02704",
        "designation": "Assistant Engineer",
        "department": "MMD-1",
        "table1_desig_dept": "Assistant Engineer\n   MMD-1",
        "office": "KHS, BPDB, Kaptai",
    },
    "Tareque Ahmed": {
        "employee_id": "1-02654",
        "designation": "Assistant Engineer",
        "department": "MMD-2",
        "table1_desig_dept": "Assistant Engineer\n   MMD-2",
        "office": "KHS, BPDB, Kaptai",
    },
    "Abhijit Chandra Paul": {
        "employee_id": "01-02283",
        "designation": "Sub-Divisional Engineer",
        "department": "EMD-2",
        "table1_desig_dept": "Sub-Divisional Engineer\n   EMD-2",
        "office": "KHS, BPDB, Kaptai",
    },
    "Gazi Md. Enayet Ullah": {
        "employee_id": "33-0331",
        "designation": "Assistant Director",
        "department": "Regional Accounts Office",
        "table1_desig_dept": "Assistant Director\nRegional Accounts Office",
        "office": "BPDB, Kaptai",
    },
    "Mohammed Ahsan Habib Chowdhury": {
        "employee_id": "01-02451",
        "designation": "Assistant Engineer",
        "department": "EMD-1",
        "table1_desig_dept": "Assistant Engineer\n   EMD-1",
        "office": "KHS, BPDB, Kaptai",
    },
    "Mahmud Hasan": {
        "employee_id": "01-1421",
        "designation": "Manager (SE)",
        "department": "KHS",
        "table1_desig_dept": "Manager (SE)",
        "office": "KHS, BPDB, Kaptai",
    },
}


class StoresEstimateGenerator:
    """
    Generates official Stores Procurement Estimate DOCX.
    Layout authority: `samples/estimate/stores/estimate.docx`
    """

    @classmethod
    def resolve_template(cls, template_path: Optional[Path] = None) -> Path:
        """Resolve the master reference template or raise a helpful FileNotFoundError."""
        if template_path:
            p = Path(template_path)
            if p.exists():
                return p
            raise FileNotFoundError(f"Specified Stores estimate template not found: {template_path}")

        # Check default template path
        if DEFAULT_STORES_ESTIMATE_TEMPLATE.exists():
            return DEFAULT_STORES_ESTIMATE_TEMPLATE

        # Try resolver
        tpl_dir = resolve_template_directory("estimate", "Stores")
        found = find_template_file(tpl_dir, preferred_names=["estimate.docx", "sample.docx"])
        if found and found.exists():
            return found

        raise FileNotFoundError(
            f"Stores Estimate reference template not found in:\n\n{tpl_dir}\n\n"
            "Please place the reference sample DOCX file (e.g. estimate.docx) in this directory."
        )

    @classmethod
    def _update_cell_personnel(cls, cell, member: Optional[PersonnelMember]):
        """
        Update person's name, BPDB ID, and designation in a committee/approval cell,
        strictly following the names and designations from samples/estimate/committee member.docx,
        while strictly preserving all static labels, committee roles, and layout formats.
        """
        if not member or not member.name_en:
            return

        spec = ESTIMATE_MEMBER_SPECS.get(member.name_en.strip())
        emp_id = (spec["employee_id"] if spec else member.employee_id) or ""
        desig_table1 = spec["table1_desig_dept"] if spec else (f"{member.designation_en}\n   {member.department}".strip() if member.department else member.designation_en)
        desig_single = spec["designation"] if spec else member.designation_en
        office_txt = (spec["office"] if spec else member.office) or "KHS, BPDB, Kaptai"

        # 1. Update Name paragraph: paragraph enclosed in parentheses e.g. '(Name)'
        for p in cell.paragraphs:
            txt = p.text.strip()
            if txt.startswith("(") and txt.endswith(")"):
                p.text = ""
                r = p.add_run(clean_xml_string(f"({member.name_en.strip()})"))
                format_run(r, font_name="Times New Roman", size_pt=10.0, bold=False)
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                break

        # 2. Update BPDB ID paragraph if member has an employee ID
        id_idx = -1
        for idx, p in enumerate(cell.paragraphs):
            if "BPDB ID:" in p.text:
                id_idx = idx
                if emp_id:
                    p.text = ""
                    r = p.add_run(clean_xml_string(f"BPDB ID: {emp_id.strip()}"))
                    format_run(r, font_name="Times New Roman", size_pt=10.0, bold=False)
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                break

        # 3. Update Designation (& Department in Table 1) following BPDB ID
        if id_idx != -1 and id_idx + 1 < len(cell.paragraphs):
            desig_p = cell.paragraphs[id_idx + 1]
            txt = desig_p.text.strip()
            # Do not overwrite role '& Member' or office lines
            if not txt.startswith("&") and not txt.startswith("Standing Committee") and "Kaptai" not in txt:
                if "\n" in desig_p.text or "\n" in desig_table1:
                    new_text = desig_table1
                else:
                    new_text = desig_single

                desig_p.text = ""
                r = desig_p.add_run(clean_xml_string(new_text))
                format_run(r, font_name="Times New Roman", size_pt=10.0, bold=False)
                desig_p.alignment = WD_ALIGN_PARAGRAPH.CENTER

        # 4. Update Office if paragraph after designation contains Kaptai and office differs
        if id_idx != -1 and id_idx + 2 < len(cell.paragraphs):
            office_p = cell.paragraphs[id_idx + 2]
            txt = office_p.text.strip()
            if "Kaptai" in txt and not txt.startswith("&") and not txt.startswith("Standing Committee"):
                if office_txt and office_txt != txt.rstrip("."):
                    office_p.text = ""
                    r = office_p.add_run(clean_xml_string(office_txt))
                    format_run(r, font_name="Times New Roman", size_pt=10.0, bold=False)
                    office_p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    @classmethod
    def generate(
        cls,
        record: ProcurementRecord,
        summary: EstimateSummary,
        output_path: Path,
        template_path: Optional[Path] = None,
    ) -> Path:
        """
        Generate the Stores Estimate DOCX from procurement data and summary.
        """
        tmpl = cls.resolve_template(template_path)
        doc = docx.Document(str(tmpl))

        # 1. Subject Paragraph (P0)
        title_text = record.title.strip()
        if title_text.lower().startswith("subject:"):
            full_subj = title_text
        elif "estimate" in title_text.lower():
            full_subj = f"Subject: {title_text}"
        else:
            clean_t = title_text.strip(' "')
            full_subj = f'Subject: Official Cost Estimate for "{clean_t}"'

        subj_p = doc.paragraphs[0]
        subj_p.text = ""
        r = subj_p.add_run(clean_xml_string(full_subj))
        format_run(r, font_name="Times New Roman", size_pt=12.0, bold=True)

        # 2. Table 0 (Item schedule & Summary rows)
        t0 = doc.tables[0]
        num_items = len(summary.items)
        existing_items = len(t0.rows) - 5  # Total rows - 1 header - 4 summary

        if num_items < existing_items:
            for _ in range(existing_items - num_items):
                t0._tbl.remove(t0.rows[1 + num_items]._tr)
        elif num_items > existing_items:
            for _ in range(num_items - existing_items):
                t0._tbl.insert(len(t0.rows) - 4, copy.deepcopy(t0.rows[1]._tr))

        # Populate item rows (1-based index)
        for idx, item in enumerate(summary.items, start=1):
            row = t0.rows[idx]
            # Col 0: Sl. No
            set_cell_clean_text(row.cells[0], str(item.serial_no), font_name="Times New Roman", size_pt=10.5, align=WD_ALIGN_PARAGRAPH.CENTER)
            # Col 1: Item / Description
            set_cell_clean_text(row.cells[1], item.description, font_name="Times New Roman", size_pt=10.5, align=WD_ALIGN_PARAGRAPH.LEFT)
            # Col 2: Technical Specification
            set_cell_multiline_text(row.cells[2], item.specification or "", font_name="Times New Roman", size_pt=10.5, align=WD_ALIGN_PARAGRAPH.LEFT)
            # Col 3: Unit
            set_cell_clean_text(row.cells[3], item.unit, font_name="Times New Roman", size_pt=10.5, align=WD_ALIGN_PARAGRAPH.CENTER)
            # Col 4: Qty.
            qty_str = f"{item.quantity:g}" if isinstance(item.quantity, Decimal) else str(item.quantity)
            set_cell_clean_text(row.cells[4], qty_str, font_name="Times New Roman", size_pt=10.5, align=WD_ALIGN_PARAGRAPH.CENTER)
            # Col 5: Unit Rate
            set_cell_clean_text(row.cells[5], format_bdt_amount(item.base_rate), font_name="Times New Roman", size_pt=10.5, align=WD_ALIGN_PARAGRAPH.CENTER)
            # Col 6: Cost (BDT)
            set_cell_clean_text(row.cells[6], format_bdt_amount(item.line_total), font_name="Times New Roman", size_pt=10.5, align=WD_ALIGN_PARAGRAPH.CENTER)

        # 3. Populate 4 Summary rows
        s_idx = 1 + num_items
        profit_overhead_ait_sum = summary.profit_amount + summary.establishment_amount + summary.income_tax_amount

        # Summary Row 1: Total
        set_cell_clean_text(t0.rows[s_idx].cells[0], "Total", font_name="Times New Roman", size_pt=10.5, align=WD_ALIGN_PARAGRAPH.CENTER)
        set_cell_clean_text(t0.rows[s_idx].cells[6], format_bdt_amount(summary.subtotal), font_name="Times New Roman", size_pt=10.5, align=WD_ALIGN_PARAGRAPH.CENTER)

        # Summary Row 2: Contractor's profit (10%) + Overhead cost (2%) + AIT (5%)
        set_cell_clean_text(
            t0.rows[s_idx + 1].cells[0],
            "Contractor's profit (10%) + Overhead cost (2%) + AIT (5%)",
            font_name="Times New Roman",
            size_pt=10.5,
            align=WD_ALIGN_PARAGRAPH.CENTER,
        )
        set_cell_clean_text(t0.rows[s_idx + 1].cells[6], format_bdt_amount(profit_overhead_ait_sum), font_name="Times New Roman", size_pt=10.5, align=WD_ALIGN_PARAGRAPH.CENTER)

        # Summary Row 3: VAT (10% on Grand Total)
        set_cell_clean_text(t0.rows[s_idx + 2].cells[0], "VAT (10% on Grand Total)", font_name="Times New Roman", size_pt=10.5, align=WD_ALIGN_PARAGRAPH.CENTER)
        set_cell_clean_text(t0.rows[s_idx + 2].cells[6], format_bdt_amount(summary.vat_amount), font_name="Times New Roman", size_pt=10.5, align=WD_ALIGN_PARAGRAPH.CENTER)

        # Summary Row 4: Grand Total
        set_cell_clean_text(t0.rows[s_idx + 3].cells[0], "Grand Total", font_name="Times New Roman", size_pt=10.5, align=WD_ALIGN_PARAGRAPH.CENTER)
        set_cell_clean_text(t0.rows[s_idx + 3].cells[6], format_bdt_amount(summary.grand_total), font_name="Times New Roman", size_pt=10.5, align=WD_ALIGN_PARAGRAPH.CENTER)

        # 4. Amount in Words
        words = amount_to_english_words(summary.grand_total)
        words_found = False
        for p in doc.paragraphs:
            if "in words:" in p.text.lower():
                p.text = ""
                r = p.add_run(f"In Words: {words}")
                format_run(r, font_name="Times New Roman", size_pt=10.5)
                words_found = True
                break

        if not words_found:
            # Look in paragraph 2 if text was cleared
            if len(doc.paragraphs) > 2:
                p = doc.paragraphs[2]
                p.text = ""
                r = p.add_run(f"In Words: {words}")
                format_run(r, font_name="Times New Roman", size_pt=10.5)

        # 5. Populate Committee and Approval Personnel (Tables 1 and 2)
        pers = record.estimate_personnel
        if pers:
            # Table 1: Specification and Estimate Committee (4 columns in Row 1)
            if len(doc.tables) > 1 and len(doc.tables[1].rows) > 1:
                t1 = doc.tables[1]
                t1_row = t1.rows[1]
                if len(t1_row.cells) > 0 and pers.member_secretary:
                    cls._update_cell_personnel(t1_row.cells[0], pers.member_secretary)
                if len(t1_row.cells) > 1 and pers.member_1:
                    cls._update_cell_personnel(t1_row.cells[1], pers.member_1)
                if len(t1_row.cells) > 2 and pers.member_2:
                    cls._update_cell_personnel(t1_row.cells[2], pers.member_2)
                if len(t1_row.cells) > 3 and pers.chairperson:
                    cls._update_cell_personnel(t1_row.cells[3], pers.chairperson)

            # Table 2: Approval Block (3 columns in Row 0)
            if len(doc.tables) > 2 and len(doc.tables[2].rows) > 0:
                t2 = doc.tables[2]
                t2_row = t2.rows[0]
                # Col 0: Proposed and Processed by
                proposed = pers.proposed_by or pers.member_secretary or pers.prepared_by
                if len(t2_row.cells) > 0 and proposed:
                    cls._update_cell_personnel(t2_row.cells[0], proposed)
                # Col 1: Certified by
                certified = pers.certified_by or pers.chairperson or pers.checked_by
                if len(t2_row.cells) > 1 and certified:
                    cls._update_cell_personnel(t2_row.cells[1], certified)
                # Col 2: Approved by
                if len(t2_row.cells) > 2 and pers.approved_by:
                    cls._update_cell_personnel(t2_row.cells[2], pers.approved_by)

        # Ensure output directory exists and save
        out_p = Path(output_path)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        doc.save(str(out_p))
        return out_p
