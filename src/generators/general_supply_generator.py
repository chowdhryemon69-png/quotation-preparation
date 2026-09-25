"""
Document Generation Module for General Supply Procurement (Stores -> General).

Generates high-fidelity DOCX documents using the master reference samples as layout templates:
1. Estimate Document:
   - Template: `samples/general_supply/estimate/estimate final.docx`
   - Output: `output/Estimate_General_Supply.docx`
   - Dynamic 7-column item table (Sl. No, Item, Technical Specification, Unit, Qty, Unit Rate, Cost (BDT))
   - 4 Summary rows: Total, Contractor's profit (10%) + Overhead (2%) + AIT (5%), VAT (10%), Grand Total
   - Committee and Approval block tables 100% preserved
   - Dynamic English amount-in-words paragraph

2. Supplier Quotations:
   - Madina Machinery Stores:
     - Template: `samples/general_supply/quotation/Madina.docx`
     - Output: `output/Quotation_Madina.docx`
     - Letterhead EMF image and signature table preserved
     - Dynamic 7-column schedule (Sl No., Description of Item, Technical Details, Qty., Unit, Rate, Total)
     - Total = Base Value only (Contractor profit, overhead, and VAT excluded)
     - Amount in words based on Base Value only
   - Rumi Enterprise:
     - Template: `samples/general_supply/quotation/Rumi.docx`
     - Output: `output/Quotation_Rumi.docx`
     - Letterhead images, bullet icons, and signature graphics preserved
     - Dynamic 6-column schedule (SL, Description, Qty, Unit, Unit Price (TK), Total Price (TK))
     - Total = Base Value only (with `/-` notation)
     - Amount in words based on Base Value only
"""

import re
import copy
from pathlib import Path
from decimal import Decimal
from datetime import datetime
from typing import Optional, Dict, Any, List

import docx
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

from src.core.models import ProcurementItem, ProcurementRecord, EstimateSummary
from src.core.calculator import calculate_estimate
from src.core.english_words import amount_to_english_words


def _find_default_estimate() -> Path:
    p = Path("D:/Quotation Preparation/samples/estimate/stores/estimate.docx")
    if p.exists():
        return p
    return Path("D:/Quotation Preparation/samples/general_supply/estimate/estimate final.docx")


def _find_default_madina() -> Path:
    p = Path("D:/Quotation Preparation/samples/quotation/stores/general/Madina.docx")
    if p.exists():
        return p
    p2 = Path("D:/Quotation Preparation/samples/Stores/quotation/Madina.docx")
    if p2.exists():
        return p2
    return Path("D:/Quotation Preparation/samples/general_supply/quotation/Madina.docx")


def _find_default_rumi() -> Path:
    p = Path("D:/Quotation Preparation/samples/Stores/quotation/Rumi.docx")
    if p.exists():
        return p
    p2 = Path("D:/Quotation Preparation/samples/quotation/stores/general/Rumi.docx")
    if p2.exists():
        return p2
    return Path("D:/Quotation Preparation/samples/general_supply/quotation/Rumi.docx")


DEFAULT_ESTIMATE_TEMPLATE = _find_default_estimate()
DEFAULT_MADINA_TEMPLATE = _find_default_madina()
DEFAULT_RUMI_TEMPLATE = _find_default_rumi()
DEFAULT_OUTPUT_DIR = Path("D:/Quotation Preparation/output")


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
    size_pt: float = 10.0,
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
    size_pt: float = 10.0,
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
    size_pt: float = 10.0,
    bold: bool = False,
    align=WD_ALIGN_PARAGRAPH.CENTER,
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


def format_date_str(date_str: str, delimiter: str = "-") -> str:
    """Normalize date string to DD-MM-YYYY or DD/MM/YYYY."""
    try:
        for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%d.%m.%Y"):
            try:
                dt = datetime.strptime(date_str.strip(), fmt)
                return dt.strftime(f"%d{delimiter}%m{delimiter}%Y")
            except ValueError:
                pass
    except Exception:
        pass
    return date_str


class GeneralSupplyEstimateGenerator:
    """
    Generates official General Supply Procurement Estimate DOCX.
    Layout authority: `samples/general_supply/estimate/estimate final.docx`
    """

    @classmethod
    def generate(
        cls,
        record: ProcurementRecord,
        summary: EstimateSummary,
        output_path: Path,
        template_path: Optional[Path] = None,
    ) -> Path:
        tmpl = template_path or DEFAULT_ESTIMATE_TEMPLATE
        if not tmpl.exists():
            raise FileNotFoundError(f"Master estimate template not found: {tmpl}")

        doc = docx.Document(str(tmpl))

        # 1. Subject Paragraph (P0)
        title_text = record.title.strip()
        if title_text.lower().startswith("subject:"):
            full_subj = title_text
        elif "estimate" in title_text.lower():
            full_subj = f"Subject: {title_text}"
        else:
            full_subj = f'Subject: Official Cost Estimate for "{title_text}"'

        subj_p = doc.paragraphs[0]
        subj_p.text = ""
        r = subj_p.add_run(clean_xml_string(full_subj))
        format_run(r, font_name="Times New Roman", size_pt=12.0, bold=True)

        # 2. Table 0 (Item schedule & Summary rows)
        t0 = doc.tables[0]
        num_items = len(summary.items)
        existing_items = len(t0.rows) - 5  # Total rows (20) - 1 header - 4 summary = 15

        if num_items < existing_items:
            for _ in range(existing_items - num_items):
                t0._tbl.remove(t0.rows[1 + num_items]._tr)
        elif num_items > existing_items:
            for _ in range(num_items - existing_items):
                t0._tbl.insert(len(t0.rows) - 4, copy.deepcopy(t0.rows[1]._tr))

        # Populate item rows
        for idx, item in enumerate(summary.items, start=1):
            row = t0.rows[idx]
            set_cell_clean_text(row.cells[0], str(item.serial_no), font_name="Times New Roman", size_pt=10.0)
            set_cell_clean_text(row.cells[1], item.description, font_name="Times New Roman", size_pt=10.0)
            set_cell_multiline_text(row.cells[2], item.specification or "", font_name="Times New Roman", size_pt=10.0)
            set_cell_clean_text(row.cells[3], item.unit, font_name="Times New Roman", size_pt=10.0)
            qty_str = f"{item.quantity:g}" if isinstance(item.quantity, Decimal) else str(item.quantity)
            set_cell_clean_text(row.cells[4], qty_str, font_name="Times New Roman", size_pt=10.0)
            set_cell_clean_text(row.cells[5], format_bdt_amount(item.base_rate), font_name="Times New Roman", size_pt=10.0)
            set_cell_clean_text(row.cells[6], format_bdt_amount(item.line_total), font_name="Times New Roman", size_pt=10.0)

        # Populate 4 Summary rows
        s_idx = 1 + num_items
        profit_overhead_ait_sum = summary.profit_amount + summary.establishment_amount + summary.income_tax_amount

        set_cell_clean_text(t0.rows[s_idx].cells[0], "Total", font_name="Times New Roman", size_pt=10.0)
        set_cell_clean_text(t0.rows[s_idx].cells[6], format_bdt_amount(summary.subtotal), font_name="Times New Roman", size_pt=10.0)

        set_cell_clean_text(
            t0.rows[s_idx + 1].cells[0],
            "Contractor's profit (10%) + Overhead cost (2%) + AIT (5%)",
            font_name="Times New Roman",
            size_pt=10.0,
        )
        set_cell_clean_text(t0.rows[s_idx + 1].cells[6], format_bdt_amount(profit_overhead_ait_sum), font_name="Times New Roman", size_pt=10.0)

        set_cell_clean_text(t0.rows[s_idx + 2].cells[0], "VAT (10% on Grand Total)", font_name="Times New Roman", size_pt=10.0)
        set_cell_clean_text(t0.rows[s_idx + 2].cells[6], format_bdt_amount(summary.vat_amount), font_name="Times New Roman", size_pt=10.0)

        set_cell_clean_text(t0.rows[s_idx + 3].cells[0], "Grand Total", font_name="Times New Roman", size_pt=10.0)
        set_cell_clean_text(t0.rows[s_idx + 3].cells[6], format_bdt_amount(summary.grand_total), font_name="Times New Roman", size_pt=10.0)

        # 3. Amount in Words (P2)
        words = amount_to_english_words(summary.grand_total)
        for p in doc.paragraphs:
            if "in words:" in p.text.lower():
                p.text = ""
                r = p.add_run(f"In Words: {words}")
                format_run(r, font_name="Times New Roman", size_pt=10.0)
                break

        output_path.parent.mkdir(parents=True, exist_ok=True)
        doc.save(str(output_path))
        return output_path


class MadinaQuotationGenerator:
    """
    Generates Madina Machinery Stores Quotation DOCX.
    Layout authority: `samples/general_supply/quotation/Madina.docx`
    """

    @classmethod
    def generate(
        cls,
        record: ProcurementRecord,
        summary: EstimateSummary,
        output_path: Path,
        template_path: Optional[Path] = None,
    ) -> Path:
        tmpl = template_path or DEFAULT_MADINA_TEMPLATE
        if not tmpl.exists():
            raise FileNotFoundError(f"Master Madina template not found: {tmpl}")

        doc = docx.Document(str(tmpl))

        # 1. Update Date and Subject in P1
        p1 = doc.paragraphs[1]
        formatted_date = format_date_str(record.date, "-")
        if len(p1.runs) > 8:
            p1.runs[8].text = f" {formatted_date}"

        clean_subj = record.title.replace('Official Cost Estimate for', '').strip(' "')
        if len(p1.runs) > 26:
            p1.runs[26].text = f": Quotation for {clean_subj}."

        # 2. Table 0 (Item schedule & Quotation Total)
        t0 = doc.tables[0]
        num_items = len(summary.items)
        existing_items = len(t0.rows) - 2  # Total rows (77) - 1 header - 1 total = 75

        if num_items < existing_items:
            for _ in range(existing_items - num_items):
                t0._tbl.remove(t0.rows[1 + num_items]._tr)
        elif num_items > existing_items:
            for _ in range(num_items - existing_items):
                t0._tbl.insert(len(t0.rows) - 1, copy.deepcopy(t0.rows[1]._tr))

        # Populate item rows
        for idx, item in enumerate(summary.items, start=1):
            row = t0.rows[idx]
            set_cell_clean_text(row.cells[0], str(item.serial_no), font_name="Bahnschrift Condensed", size_pt=10.0)
            set_cell_clean_text(row.cells[1], item.description, font_name="Bahnschrift Condensed", size_pt=10.0, align=WD_ALIGN_PARAGRAPH.LEFT)
            set_cell_multiline_text(row.cells[2], item.specification or "", font_name="Bahnschrift Condensed", size_pt=10.0, align=WD_ALIGN_PARAGRAPH.LEFT)
            qty_str = f"{item.quantity:g}" if isinstance(item.quantity, Decimal) else str(item.quantity)
            set_cell_clean_text(row.cells[3], qty_str, font_name="Bahnschrift Condensed", size_pt=10.0)
            set_cell_clean_text(row.cells[4], item.unit, font_name="Bahnschrift Condensed", size_pt=10.0)
            set_cell_clean_text(row.cells[5], format_bdt_amount(item.base_rate), font_name="Bahnschrift Condensed", size_pt=10.0)
            set_cell_clean_text(row.cells[6], format_bdt_amount(item.line_total), font_name="Bahnschrift Condensed", size_pt=10.0)

        # Quotation Total = Base Procurement Value Only
        tot_row = t0.rows[1 + num_items]
        set_cell_clean_text(tot_row.cells[6], format_bdt_amount(summary.subtotal), font_name="Bahnschrift Condensed", size_pt=10.0)

        # 3. Update Amount in Words (P3)
        p3 = doc.paragraphs[3]
        words = amount_to_english_words(summary.subtotal)
        p3.runs[0].text = f"{words} "
        for r_idx in range(1, 7):
            p3.runs[r_idx].text = ""

        output_path.parent.mkdir(parents=True, exist_ok=True)
        doc.save(str(output_path))
        return output_path


class RumiQuotationGenerator:
    """
    Generates Rumi Enterprise Quotation DOCX.
    Layout authority: `samples/general_supply/quotation/Rumi.docx`
    """

    @classmethod
    def generate(
        cls,
        record: ProcurementRecord,
        summary: EstimateSummary,
        output_path: Path,
        template_path: Optional[Path] = None,
    ) -> Path:
        tmpl = template_path or DEFAULT_RUMI_TEMPLATE
        if not tmpl.exists():
            raise FileNotFoundError(f"Master Rumi template not found: {tmpl}")

        doc = docx.Document(str(tmpl))

        # 1. Update Date in P1
        p1 = doc.paragraphs[1]
        formatted_date = format_date_str(record.date, "/")
        if len(p1.runs) > 7:
            p1.runs[7].text = formatted_date
            for r_idx in range(8, len(p1.runs)):
                p1.runs[r_idx].text = ""

        # 2. Update Subject in P7
        clean_subj = record.title.replace('Official Cost Estimate for', '').strip(' "')
        p7 = doc.paragraphs[7]
        if len(p7.runs) > 2:
            p7.runs[2].text = f'"{clean_subj}"'
            for r_idx in range(3, len(p7.runs)):
                p7.runs[r_idx].text = ""

        # 3. Table 0 (Item schedule & Quotation Total)
        t0 = doc.tables[0]
        num_items = len(summary.items)
        existing_items = len(t0.rows) - 2  # Total rows (4) - 1 header - 1 total = 2

        if num_items < existing_items:
            for _ in range(existing_items - num_items):
                t0._tbl.remove(t0.rows[1 + num_items]._tr)
        elif num_items > existing_items:
            for _ in range(num_items - existing_items):
                t0._tbl.insert(len(t0.rows) - 1, copy.deepcopy(t0.rows[1]._tr))

        # Populate item rows
        for idx, item in enumerate(summary.items, start=1):
            row = t0.rows[idx]
            set_cell_clean_text(row.cells[0], str(item.serial_no), font_name="Times New Roman", size_pt=12.0)
            desc_text = item.description
            if item.specification:
                desc_text += f"\n{item.specification}"
            set_cell_multiline_text(
                row.cells[1],
                desc_text,
                font_name="Times New Roman",
                size_pt=12.0,
                align=WD_ALIGN_PARAGRAPH.LEFT,
            )
            qty_str = f"{item.quantity:g}" if isinstance(item.quantity, Decimal) else str(item.quantity)
            set_cell_clean_text(row.cells[2], qty_str, font_name="Times New Roman", size_pt=12.0)
            set_cell_clean_text(row.cells[3], item.unit, font_name="Times New Roman", size_pt=12.0)
            set_cell_clean_text(row.cells[4], format_bdt_amount(item.base_rate), font_name="Times New Roman", size_pt=12.0)
            set_cell_clean_text(row.cells[5], f"{format_bdt_amount(item.line_total)}/-", font_name="Times New Roman", size_pt=12.0)

        # Quotation Total = Base Procurement Value Only
        tot_row = t0.rows[1 + num_items]
        set_cell_clean_text(
            tot_row.cells[5],
            f"{format_bdt_amount(summary.subtotal)}/-",
            font_name="Times New Roman",
            size_pt=12.0,
            bold=True,
        )

        # 4. Update Amount in Words (P10)
        p10 = doc.paragraphs[10]
        words = amount_to_english_words(summary.subtotal)
        if len(p10.runs) > 2:
            p10.runs[2].text = words
            for r_idx in range(3, len(p10.runs)):
                p10.runs[r_idx].text = ""

        output_path.parent.mkdir(parents=True, exist_ok=True)
        doc.save(str(output_path))
        return output_path


def generate_general_supply_documents(
    record: ProcurementRecord,
    output_dir: Optional[Path] = None,
    overwrite: bool = True,
) -> Dict[str, Path]:
    """
    Generate all 3 General Supply procurement documents:
    1. Estimate_General_Supply.docx
    2. Quotation_Madina.docx
    3. Quotation_Rumi.docx

    Returns a dict mapping document key to output Path.
    """
    out_dir = output_dir or DEFAULT_OUTPUT_DIR
    out_dir.mkdir(parents=True, exist_ok=True)

    summary = calculate_estimate(record.items)

    est_path = out_dir / "Estimate_General_Supply.docx"
    madina_path = out_dir / "Quotation_Madina.docx"
    rumi_path = out_dir / "Quotation_Rumi.docx"

    if not overwrite:
        # Generate non-colliding filenames if exists
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        if est_path.exists():
            est_path = out_dir / f"Estimate_General_Supply_{timestamp}.docx"
        if madina_path.exists():
            madina_path = out_dir / f"Quotation_Madina_{timestamp}.docx"
        if rumi_path.exists():
            rumi_path = out_dir / f"Quotation_Rumi_{timestamp}.docx"

    GeneralSupplyEstimateGenerator.generate(record, summary, est_path)
    MadinaQuotationGenerator.generate(record, summary, madina_path)
    RumiQuotationGenerator.generate(record, summary, rumi_path)

    return {
        "estimate": est_path,
        "madina_quotation": madina_path,
        "rumi_quotation": rumi_path,
    }
