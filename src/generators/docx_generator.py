"""
High-Fidelity Document Generation Engine for Stationery Procurement (Milestone 3).

Sample-Driven Architecture:
1. Estimate Document (`output/estimate_stationery.docx`):
   - Derives directly from the master sample `samples/stationery/estimate/estimate-stationary.docx` (READ-ONLY)
   - Preserves 100% of the Legal page layout (8.5" x 14"), margins, borders, and section properties
   - Populates the 6-column item schedule (SL, Description, Quantity in Bengali digits, Unit, Base Rate, Line Total)
   - Populates the 4 verified calculation summary rows (Subtotal, 17% Additions, 10% VAT, Grand Total)
   - Populates the dynamic Bengali amount-in-words paragraph
   - Preserves the 4-member Specification & Estimation Committee block (Table 1)
   - Preserves the 3-member Recommendation & Approval block (Table 2)

2. Supplier Quotations (`output/quotation_supplier_1.docx`, `output/quotation_supplier_2.docx`, `output/quotation_supplier_3.docx`):
   - Derives directly from the official blank quotation pads:
     - Supplier 1: `templates/quotation_pads/stationery/Stationary-1.docx` (EMF vector header preserved)
     - Supplier 2: `templates/quotation_pads/stationery/Stationary-2.docx` (JPG raster header preserved)
     - Supplier 3: `templates/quotation_pads/stationery/Stationary-3.docx` (Clean text header preserved)
   - Preserves original supplier letterheads, embedded media, page geometry (A4), and margins
   - Populates reference/date line, recipient address block, and subject
   - Populates 5-column rate schedule (SL, Description, Quantity='১', Unit, Supplier Unit Rate)
   - Total row = SUM(Supplier Rates)
   - Dynamic Bengali amount-in-words conversion
   - Standard disclaimer statement (Profit, Overhead & VAT excluded)
   - Supplier-specific endorsement closing box
   - Quotation documents strictly DO NOT contain estimate overhead/tax calculation rows
"""

import re
import copy
from pathlib import Path
from decimal import Decimal
from typing import Optional, List
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import parse_xml, OxmlElement
from docx.oxml.ns import nsdecls, qn

from src.core.models import (
    ProcurementRequest,
    EstimateSummary,
    SupplierQuotation,
    CommitteeMember,
)
from src.core.bangla_words import english_to_bangla_digits, amount_to_bangla_words


# Standard Bengali Fonts
FONT_SUTONNY = "SutonnyMJ"
FONT_NIKOSH = "Nikosh"
FONT_TIMES = "Times New Roman"

DEFAULT_ESTIMATE_TEMPLATE = Path("D:/Quotation Preparation/samples/stationery/estimate/estimate-stationary.docx")


def clean_xml_string(s: str) -> str:
    """Sanitize strings to ensure strict XML 1.0 character validity."""
    if not s:
        return ""
    s = s.replace("\x0b", "\n").replace("\x0c", "\n").replace("\x00", "")
    return re.sub(r"[^\x09\x0A\x0D\x20-\uD7FF\uE000-\uFFFD]", "", s)


def set_table_borders(table):
    """Apply standard single thin borders to a table."""
    tblPr = table._tbl.tblPr
    borders_elm = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '</w:tblBorders>'
    )
    tblPr.append(borders_elm)


def set_cell_width(cell, width_dxa: int):
    """Set explicit cell width in dxa (1/20th of a point)."""
    tcPr = cell._tc.get_or_add_tcPr()
    tcW = parse_xml(f'<w:tcW {nsdecls("w")} w:w="{width_dxa}" w:type="dxa"/>')
    tcPr.append(tcW)


def set_cell_margins(cell, top=60, bottom=60, left=100, right=100):
    """Set cell internal margins (padding) in dxa."""
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'<w:top w:w="{top}" w:type="dxa"/>'
        f'<w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'<w:left w:w="{left}" w:type="dxa"/>'
        f'<w:right w:w="{right}" w:type="dxa"/>'
        '</w:tcMar>'
    )
    tcPr.append(tcMar)


def format_run(run, font_name: str = FONT_SUTONNY, size_pt: float = 12.0, bold: bool = False, color_rgb: Optional[RGBColor] = None):
    """Apply font family, size, boldness, and color to a run."""
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.bold = bold
    if color_rgb:
        run.font.color.rgb = color_rgb
    rPr = run._r.get_or_add_rPr()
    rFonts = parse_xml(
        f'<w:rFonts {nsdecls("w")} w:ascii="{font_name}" w:hAnsi="{font_name}" w:cs="{font_name}"/>'
    )
    rPr.append(rFonts)


def update_cell_text(cell, text: str, font_name: str = FONT_SUTONNY, size_pt: float = 12.0, bold: bool = False, align=WD_ALIGN_PARAGRAPH.LEFT):
    """Replace cell text with proper font, size, boldness, and alignment."""
    cell.paragraphs[0].text = ""
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    run = p.add_run(clean_xml_string(str(text)))
    format_run(run, font_name=font_name, size_pt=size_pt, bold=bold)


class StationeryEstimateGenerator:
    """
    Generates the official stationery procurement estimate document.
    Sample-driven: Uses `estimate-stationary.docx` as layout reference.
    """

    @classmethod
    def generate(
        cls,
        request: ProcurementRequest,
        summary: EstimateSummary,
        output_path: Path,
        template_path: Optional[Path] = None,
        committee_members: Optional[List[CommitteeMember]] = None,
    ) -> Path:
        """
        Generate the Estimate DOCX document.
        If the master reference sample exists, loads it read-only and populates it.
        Otherwise falls back to high-fidelity programmatic creation.
        """
        tmpl_path = template_path or DEFAULT_ESTIMATE_TEMPLATE

        if tmpl_path.exists():
            return cls._generate_from_sample(request, summary, output_path, tmpl_path)
        else:
            return cls._generate_from_scratch(request, summary, output_path, committee_members)

    @classmethod
    def _generate_from_sample(
        cls,
        request: ProcurementRequest,
        summary: EstimateSummary,
        output_path: Path,
        template_path: Path,
    ) -> Path:
        """Populate the estimate starting directly from the authoritative master sample."""
        doc = docx.Document(str(template_path))

        # 1. Update Subject Paragraph
        subj_text = request.subject or "KY©dzjx cvwb we`y¨r †K‡›`ªi hvwš¿K msiÿY wefvM-1 Gi `vßwiK Kv‡R e¨env‡ii Rb¨ ‡÷kbvwi gvjvgvj mieivn Kv‡Ri cÖv°jb|"
        if not subj_text.startswith("welq"):
            subj_text = f"welq: {subj_text}"

        for p in doc.paragraphs:
            if "welq" in p.text:
                p.text = ""
                r = p.add_run(clean_xml_string(subj_text))
                format_run(r, font_name=FONT_SUTONNY, size_pt=14.0)
                break

        # 2. Update Table 0 (Item schedule & Summary rows)
        t0 = doc.tables[0]
        num_items = len(summary.items)
        existing_total_rows = len(t0.rows)
        existing_items_count = existing_total_rows - 5  # 58 - 1 (hdr) - 4 (calc) = 53

        # Dynamically adjust rows if item count differs from 53
        if num_items < existing_items_count:
            # Remove surplus rows before summary rows
            for _ in range(existing_items_count - num_items):
                t0._tbl.remove(t0.rows[1 + num_items]._tr)
        elif num_items > existing_items_count:
            # Clone and insert extra rows before summary rows
            for _ in range(num_items - existing_items_count):
                cloned_tr = copy.deepcopy(t0.rows[1]._tr)
                t0._tbl.insert(len(t0.rows) - 4, cloned_tr)

        # Populate item rows
        for idx, item in enumerate(summary.items, start=1):
            row = t0.rows[idx]

            # 1. Serial No.
            update_cell_text(row.cells[0], str(item.serial_no), font_name=FONT_TIMES, size_pt=12.0, align=WD_ALIGN_PARAGRAPH.CENTER)

            # 2. Description
            update_cell_text(row.cells[1], item.description, font_name=FONT_SUTONNY, size_pt=12.0, align=WD_ALIGN_PARAGRAPH.LEFT)

            # 3. Quantity (Bengali digits as in sample)
            qty_num = int(item.quantity) if item.quantity == item.quantity.to_integral() else str(item.quantity)
            qty_str = english_to_bangla_digits(qty_num)
            update_cell_text(row.cells[2], qty_str, font_name=FONT_NIKOSH, size_pt=12.0, align=WD_ALIGN_PARAGRAPH.CENTER)

            # 4. Unit
            update_cell_text(row.cells[3], item.unit, font_name=FONT_SUTONNY, size_pt=12.0, align=WD_ALIGN_PARAGRAPH.CENTER)

            # 5. Rate
            rate_val = f"{item.base_rate:,.0f}" if item.base_rate == item.base_rate.to_integral() else f"{item.base_rate:,.2f}"
            update_cell_text(row.cells[4], rate_val, font_name=FONT_TIMES, size_pt=12.0, align=WD_ALIGN_PARAGRAPH.RIGHT)

            # 6. Line Total
            line_tot_val = f"{item.line_total:,.0f}" if item.line_total == item.line_total.to_integral() else f"{item.line_total:,.2f}"
            update_cell_text(row.cells[5], line_tot_val, font_name=FONT_TIMES, size_pt=12.0, align=WD_ALIGN_PARAGRAPH.RIGHT)

        # Populate the 4 Summary Rows
        summary_start_idx = 1 + num_items
        calc_values = [
            ("UvKv", f"{summary.subtotal:,.0f}", False),
            ("{(wVKv`v‡ii jf¨vsk (10%) + ms¯’vcb e¨q (2%) + AvqKi (5%)}", f"{summary.combined_addition_amount:,.0f}", False),
            ("f¨vU (10%)", f"{summary.vat_amount:,.0f}", False),
            ("‡gvU", f"{summary.grand_total:,.0f}", True),
        ]

        for i, (label, val_str, is_bold) in enumerate(calc_values):
            r_idx = summary_start_idx + i
            row = t0.rows[r_idx]
            # Left cell (Cols 0-4 are merged in the sample)
            update_cell_text(row.cells[0], label, font_name=FONT_SUTONNY, size_pt=12.0, bold=is_bold, align=WD_ALIGN_PARAGRAPH.RIGHT)
            # Right cell (Col 5)
            update_cell_text(row.cells[5], val_str, font_name=FONT_TIMES, size_pt=12.0, bold=is_bold, align=WD_ALIGN_PARAGRAPH.RIGHT)

        # 3. Update Amount in Words Paragraph
        for p in doc.paragraphs:
            if "K_vq" in p.text or "কথায়" in p.text:
                p.text = ""
                r_lbl = p.add_run("K_vq: ")
                format_run(r_lbl, font_name=FONT_SUTONNY, size_pt=12.0)
                r_val = p.add_run(clean_xml_string(summary.amount_in_words))
                format_run(r_val, font_name=FONT_NIKOSH, size_pt=12.0)
                break

        # Save to output path
        output_path.parent.mkdir(parents=True, exist_ok=True)
        doc.save(str(output_path))
        return output_path

    @classmethod
    def _generate_from_scratch(
        cls,
        request: ProcurementRequest,
        summary: EstimateSummary,
        output_path: Path,
        committee_members: Optional[List[CommitteeMember]] = None,
    ) -> Path:
        """Fallback generator creating the complete Legal estimate from scratch."""
        doc = docx.Document()
        section = doc.sections[0]

        # Legal Page Geometry
        section.page_width = Pt(612)      # 8.5 inches
        section.page_height = Pt(1008)    # 14.0 inches
        section.top_margin = Pt(70.9)
        section.bottom_margin = Pt(56.7)
        section.left_margin = Pt(56.7)
        section.right_margin = Pt(42.5)

        subj_text = request.subject or "KY©dzjx cvwb we`y¨r †K‡›`ªi hvwš¿K msiÿY wefvM-1 Gi `vßwiK Kv‡R e¨env‡ii Rb¨ ‡÷kbvwi gvjvgvj mieivn Kv‡Ri cÖv°jb|"
        if not subj_text.startswith("welq"):
            subj_text = f"welq: {subj_text}"

        p_subj = doc.add_paragraph()
        p_subj.paragraph_format.space_before = Pt(0)
        p_subj.paragraph_format.space_after = Pt(6)
        run_subj = p_subj.add_run(clean_xml_string(subj_text))
        format_run(run_subj, font_name=FONT_SUTONNY, size_pt=14.0, bold=False)

        col_widths = [777, 3469, 946, 1285, 1580, 1673]
        total_rows = 1 + len(summary.items) + 4
        table = doc.add_table(rows=total_rows, cols=6)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_table_borders(table)

        headers = ["µt bs", "gvjvgv‡ji weeiY", "cwigvY", "GKK", "`i", "‡gvU UvKv"]
        for ci, title in enumerate(headers):
            cell = table.cell(0, ci)
            set_cell_width(cell, col_widths[ci])
            set_cell_margins(cell, top=60, bottom=60, left=60, right=60)
            update_cell_text(cell, title, font_name=FONT_SUTONNY, size_pt=12.0, align=WD_ALIGN_PARAGRAPH.CENTER)

        for idx, item in enumerate(summary.items, start=1):
            row_cells = table.rows[idx].cells
            qty_num = int(item.quantity) if item.quantity == item.quantity.to_integral() else str(item.quantity)
            qty_str = english_to_bangla_digits(qty_num)
            rate_val = f"{item.base_rate:,.0f}" if item.base_rate == item.base_rate.to_integral() else f"{item.base_rate:,.2f}"
            line_tot_val = f"{item.line_total:,.0f}" if item.line_total == item.line_total.to_integral() else f"{item.line_total:,.2f}"

            update_cell_text(row_cells[0], str(item.serial_no), font_name=FONT_TIMES, size_pt=12.0, align=WD_ALIGN_PARAGRAPH.CENTER)
            update_cell_text(row_cells[1], item.description, font_name=FONT_SUTONNY, size_pt=12.0, align=WD_ALIGN_PARAGRAPH.LEFT)
            update_cell_text(row_cells[2], qty_str, font_name=FONT_NIKOSH, size_pt=12.0, align=WD_ALIGN_PARAGRAPH.CENTER)
            update_cell_text(row_cells[3], item.unit, font_name=FONT_SUTONNY, size_pt=12.0, align=WD_ALIGN_PARAGRAPH.CENTER)
            update_cell_text(row_cells[4], rate_val, font_name=FONT_TIMES, size_pt=12.0, align=WD_ALIGN_PARAGRAPH.RIGHT)
            update_cell_text(row_cells[5], line_tot_val, font_name=FONT_TIMES, size_pt=12.0, align=WD_ALIGN_PARAGRAPH.RIGHT)

            for ci, c in enumerate(row_cells):
                set_cell_width(c, col_widths[ci])
                set_cell_margins(c, top=40, bottom=40, left=50, right=50)

        start_summary_idx = 1 + len(summary.items)
        calc_rows_data = [
            ("UvKv", f"{summary.subtotal:,.0f}", False),
            ("{(wVKv`v‡ii jf¨vsk (10%) + ms¯’vcb e¨q (2%) + AvqKi (5%)}", f"{summary.combined_addition_amount:,.0f}", False),
            ("f¨vU (10%)", f"{summary.vat_amount:,.0f}", False),
            ("‡gvU", f"{summary.grand_total:,.0f}", True),
        ]

        for i, (label, val, is_bold) in enumerate(calc_rows_data):
            row_idx = start_summary_idx + i
            row = table.rows[row_idx]
            cell_left = row.cells[0]
            for col_idx in range(1, 5):
                cell_left.merge(row.cells[col_idx])
            set_cell_margins(cell_left, top=50, bottom=50, left=80, right=80)
            update_cell_text(cell_left, label, font_name=FONT_SUTONNY, size_pt=12.0, bold=is_bold, align=WD_ALIGN_PARAGRAPH.RIGHT)

            cell_right = row.cells[5]
            set_cell_width(cell_right, col_widths[5])
            set_cell_margins(cell_right, top=50, bottom=50, left=50, right=50)
            update_cell_text(cell_right, val, font_name=FONT_TIMES, size_pt=12.0, bold=is_bold, align=WD_ALIGN_PARAGRAPH.RIGHT)

        p_words = doc.add_paragraph()
        p_words.paragraph_format.space_before = Pt(8)
        p_words.paragraph_format.space_after = Pt(12)
        r_w_lbl = p_words.add_run("K_vq: ")
        format_run(r_w_lbl, font_name=FONT_SUTONNY, size_pt=12.0)
        r_w_txt = p_words.add_run(clean_xml_string(summary.amount_in_words))
        format_run(r_w_txt, font_name=FONT_NIKOSH, size_pt=12.0)

        # Tables 1 & 2 (Committee & Approval)
        t2 = doc.add_table(rows=2, cols=4)
        t2.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_table_borders(t2)
        t2_widths = [3005, 2381, 2614, 2615]
        t2_r1 = t2.cell(0, 0)
        for ci in range(1, 4):
            t2_r1.merge(t2.cell(0, ci))
        update_cell_text(t2_r1, "বিনির্দেশ ও প্রাক্কলন কমিটি", font_name=FONT_NIKOSH, size_pt=12.0, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)

        default_members = [
            "(†gvnv¤§` GiwKqv‡ig †PŠayix Bgb)\nAvBwW bs- 1-02704\nmnKvix cÖ‡KŠkjx\nhvwš¿K msiÿY wefvM-1\nKcvwe‡K, weD‡ev, KvßvB",
            "(তারেক আহমেদ)\nAvBwW bs- 1-02654\nmnKvix cÖ‡KŠkjx\nhvwš¿K msiÿY wefvM-2\nKcvwe‡K, weD‡ev, KvßvB",
            "(গাজী মোঃ এনায়েত উল্লাহ)\nAvBwW bs- ৩৩-০৩৩১\nmnKvix cwiPvjK (wnmve)\nAvwn`, weD‡ev, KvßvB",
            "(‡gvt Kqmyj evix)\nAvBwW bs- 1-01948\nwbe©vnx cÖ‡KŠkjx\nhvwš¿K msiÿY wefvM-1\nKcvwe‡K, weD‡ev, KvßvB",
        ]
        for ci in range(4):
            c = t2.cell(1, ci)
            set_cell_width(c, t2_widths[ci])
            set_cell_margins(c, top=200, bottom=80, left=50, right=50)
            update_cell_text(c, default_members[ci], font_name=FONT_SUTONNY, size_pt=11.0, align=WD_ALIGN_PARAGRAPH.CENTER)

        doc.add_paragraph()

        t3 = doc.add_table(rows=1, cols=3)
        t3.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_table_borders(t3)
        t3_widths = [3359, 3391, 3387]
        t3_texts = [
            "cÖ¯Ívebv I cÖwµqvKvix\n\n(†gvnv¤§` GiwKqv‡ig †PŠayix Bgb)\nAvBwW bs- 1-02704\nmnKvix cÖ‡KŠkjx\nhvwš¿K msiÿY wefvM-1\nKcvwe‡K, weD‡ev, KvßvB",
            "cÖZ¨qbKvix\n\n(‡gvt Kqmyj evix)\nAvBwW bs- 1-01948\nwbe©vnx cÖ‡KŠkjx\nhvwš¿K msiÿY wefvM-1\nKcvwe‡K, weD‡ev, KvßvB",
            "Aby‡gv`bKvix\n\n(gvngy` nvmvb)\nAvBwW bs- 01-1421\ne¨e¯’vcK\nKcvwe‡K, weD‡ev, KvßvB",
        ]
        for ci in range(3):
            c = t3.cell(0, ci)
            set_cell_width(c, t3_widths[ci])
            set_cell_margins(c, top=100, bottom=80, left=60, right=60)
            update_cell_text(c, t3_texts[ci], font_name=FONT_SUTONNY, size_pt=11.0, align=WD_ALIGN_PARAGRAPH.CENTER)

        output_path.parent.mkdir(parents=True, exist_ok=True)
        doc.save(str(output_path))
        return output_path


class StationeryQuotationGenerator:
    """
    Generates Supplier Quotation documents using the official blank quotation pads.
    Preserves all original headers, embedded media, and page geometries.
    """

    SUPPLIER_SIGNATURES = {
        "supplier_1": "c‡ÿ\n‡gmvm© i‡qj †÷kbvix",
        "supplier_2": "c‡ÿ\n‡gmvm© wgRvb GÐ eªv`vim",
        "supplier_3": "c‡ÿ\n‡gmvm© jybv †÷kbvix",
    }

    @classmethod
    def generate(
        cls,
        quotation: SupplierQuotation,
        request: ProcurementRequest,
        template_path: Path,
        output_path: Path,
    ) -> Path:
        """
        Populate a supplier quotation from an existing quotation pad template.
        The template is opened read-only and preserved entirely.
        """
        if not template_path.exists():
            raise FileNotFoundError(f"Quotation pad template not found: {template_path}")

        doc = docx.Document(str(template_path))

        # 1. Handle Reference No & Date Line
        is_pad_3 = "stationary-3" in template_path.name.lower()
        ref_no = quotation.quotation_no or request.reference_no or "01"
        date_str = quotation.quotation_date or request.request_date or "24-09-2026"

        if is_pad_3:
            ref_date_text = f"Ref: {ref_no:<60} Date: {date_str}"
        else:
            ref_date_text = f"¯§viK bs- {ref_no:<30} ZvwiL: {date_str}"

        found_ref = False
        for p in doc.paragraphs:
            if "¯§viK" in p.text or "Ref:" in p.text or "viK" in p.text:
                p.text = ""
                r = p.add_run(clean_xml_string(ref_date_text))
                format_run(r, font_name=FONT_TIMES if is_pad_3 else FONT_SUTONNY, size_pt=12.0)
                found_ref = True
                break

        if not found_ref:
            p_ref = doc.add_paragraph()
            r = p_ref.add_run(clean_xml_string(ref_date_text))
            format_run(r, font_name=FONT_TIMES if is_pad_3 else FONT_SUTONNY, size_pt=12.0)

        # Simulation Warning (if in simulation mode)
        if quotation.is_simulation:
            p_sim = doc.add_paragraph()
            p_sim.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_sim.paragraph_format.space_before = Pt(4)
            p_sim.paragraph_format.space_after = Pt(4)
            r_sim = p_sim.add_run("[ SIMULATION / NOT AN ACTUAL SUPPLIER QUOTATION ]")
            format_run(r_sim, font_name=FONT_TIMES, size_pt=12.0, bold=True, color_rgb=RGBColor(200, 0, 0))

        # 2. Addressee Block
        addressee_lines = [
            "eivei,",
            "wbe©vnx cÖ‡KŠkjx",
            "hvwš¿K msiÿY wefvM-1",
            "Kcvwe‡K, KvßvB|",
        ]
        p_addr = doc.add_paragraph()
        p_addr.paragraph_format.space_before = Pt(2)
        p_addr.paragraph_format.space_after = Pt(4)
        p_addr.paragraph_format.line_spacing = 1.15
        for i, line in enumerate(addressee_lines):
            r = p_addr.add_run(clean_xml_string(line) + ("\n" if i < len(addressee_lines) - 1 else ""))
            format_run(r, font_name=FONT_SUTONNY, size_pt=12.0)

        # 3. Subject Line
        subj = request.subject or "KY©dzjx cvwb we`y¨r †K‡›`ªi, hvwš¿K msiÿY wefvM-1 Gi `vßwiK Kv‡R e¨env‡ii Rb¨ ‡÷kbvwi gvjvgvj mieivn Kv‡Ri †Kv‡Ukb|"
        if not subj.startswith("welq"):
            subj = f"welqt {subj}"

        p_subj = doc.add_paragraph()
        p_subj.paragraph_format.space_before = Pt(2)
        p_subj.paragraph_format.space_after = Pt(6)
        r_subj = p_subj.add_run(clean_xml_string(subj))
        format_run(r_subj, font_name=FONT_SUTONNY, size_pt=12.0)

        # 4. Table: 5-Column Quotation Schedule
        col_widths = [806, 4549, 900, 1170, 1333]
        total_rows = 1 + len(quotation.items) + 1
        table = doc.add_table(rows=total_rows, cols=5)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_table_borders(table)

        # Header
        headers = ["µt bs", "gvjvgv‡ji weeiY", "cwigvY", "GKK", "`i"]
        for ci, title in enumerate(headers):
            cell = table.cell(0, ci)
            set_cell_width(cell, col_widths[ci])
            set_cell_margins(cell, top=50, bottom=50, left=50, right=50)
            update_cell_text(cell, title, font_name=FONT_SUTONNY, size_pt=12.0, align=WD_ALIGN_PARAGRAPH.CENTER)

        # Item Rows
        for idx, item in enumerate(quotation.items, start=1):
            row_cells = table.rows[idx].cells

            # 1. Serial No.
            update_cell_text(row_cells[0], str(item.serial_no), font_name=FONT_TIMES, size_pt=12.0, align=WD_ALIGN_PARAGRAPH.CENTER)

            # 2. Description
            update_cell_text(row_cells[1], item.description, font_name=FONT_SUTONNY, size_pt=12.0, align=WD_ALIGN_PARAGRAPH.LEFT)

            # 3. Quantity: Constant '১' for quotation unit schedule
            update_cell_text(row_cells[2], "১", font_name=FONT_NIKOSH, size_pt=12.0, align=WD_ALIGN_PARAGRAPH.CENTER)

            # 4. Unit
            update_cell_text(row_cells[3], item.unit, font_name=FONT_SUTONNY, size_pt=12.0, align=WD_ALIGN_PARAGRAPH.CENTER)

            # 5. Supplier Rate
            rate_str = f"{item.supplier_rate:,.0f}" if item.supplier_rate == item.supplier_rate.to_integral() else f"{item.supplier_rate:,.2f}"
            update_cell_text(row_cells[4], rate_str, font_name=FONT_TIMES, size_pt=12.0, align=WD_ALIGN_PARAGRAPH.RIGHT)

            for ci, c in enumerate(row_cells):
                set_cell_width(c, col_widths[ci])
                set_cell_margins(c, top=40, bottom=40, left=50, right=50)

        # Total Row: Merged cols 0-3 with '‡gvU', Col 4 with schedule rate sum
        total_row_idx = 1 + len(quotation.items)
        tot_row = table.rows[total_row_idx]
        cell_tot_left = tot_row.cells[0]
        for ci in range(1, 4):
            cell_tot_left.merge(tot_row.cells[ci])
        set_cell_margins(cell_tot_left, top=50, bottom=50, left=60, right=60)
        update_cell_text(cell_tot_left, "‡gvU", font_name=FONT_SUTONNY, size_pt=12.0, bold=True, align=WD_ALIGN_PARAGRAPH.RIGHT)

        cell_tot_right = tot_row.cells[4]
        set_cell_width(cell_tot_right, col_widths[4])
        set_cell_margins(cell_tot_right, top=50, bottom=50, left=50, right=50)

        display_total = quotation.schedule_total if quotation.schedule_total > Decimal("0") else quotation.total_amount
        tot_val = f"{display_total:,.0f}" if display_total == display_total.to_integral() else f"{display_total:,.2f}"
        update_cell_text(cell_tot_right, tot_val, font_name=FONT_TIMES, size_pt=12.0, bold=True, align=WD_ALIGN_PARAGRAPH.RIGHT)

        # 5. Amount in Words
        p_words = doc.add_paragraph()
        p_words.paragraph_format.space_before = Pt(6)
        p_words.paragraph_format.space_after = Pt(4)
        r_w_lbl = p_words.add_run("কথায়: ")
        format_run(r_w_lbl, font_name=FONT_NIKOSH, size_pt=12.0)
        display_words = amount_to_bangla_words(display_total)
        r_w_val = p_words.add_run(clean_xml_string(display_words))
        format_run(r_w_val, font_name=FONT_NIKOSH, size_pt=12.0)

        # 6. Standard Disclaimer Statement
        p_disc = doc.add_paragraph()
        p_disc.paragraph_format.space_before = Pt(2)
        p_disc.paragraph_format.space_after = Pt(10)
        r_disc = p_disc.add_run("we: `ª: wVKv`v‡ii jf¨vsk, ms¯’vcb e¨q I f¨vU AšÍf©~³ bq|")
        format_run(r_disc, font_name=FONT_SUTONNY, size_pt=12.0)

        # 7. Supplier Closing / Signature Box
        sign_table = doc.add_table(rows=1, cols=1)
        sign_table.alignment = WD_TABLE_ALIGNMENT.RIGHT
        set_table_borders(sign_table)
        sign_cell = sign_table.cell(0, 0)
        set_cell_width(sign_cell, 3200)
        set_cell_margins(sign_cell, top=80, bottom=80, left=80, right=80)
        sign_text = cls.SUPPLIER_SIGNATURES.get(quotation.supplier_id, f"c‡ÿ\n{quotation.supplier_name}")
        update_cell_text(sign_cell, sign_text, font_name=FONT_SUTONNY, size_pt=12.0, align=WD_ALIGN_PARAGRAPH.CENTER)

        output_path.parent.mkdir(parents=True, exist_ok=True)
        doc.save(str(output_path))
        return output_path
