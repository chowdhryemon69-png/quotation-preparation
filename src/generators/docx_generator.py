"""
High-Fidelity Document Generation Engine for Stationery Procurement.

Generates:
1. Estimate Document (`output/estimate_stationery.docx`):
   - Legal page layout (8.5" x 14") with verified exact margins
   - 6-column item schedule (SL, Description, Quantity, Unit, Base Rate, Line Total)
   - Verified 4-tier calculation summary rows (Subtotal, 17% Additions, 10% VAT, Grand Total)
   - Dynamic Bengali amount-in-words conversion
   - 4-member Specification & Estimation Committee block
   - 3-member Recommendation & Approval block

2. Supplier Quotations (`output/quotation_supplier_1.docx`, etc.):
   - Preserves original supplier letterheads, EMF/JPG embedded media, and geometry
   - A4 page layout
   - 5-column rate schedule (SL, Description, Quantity='১', Unit, Supplier Unit Rate)
   - Total row = SUM(Supplier Rates)
   - Dynamic Bengali amount-in-words conversion
   - Standard disclaimer statement (Profit, Overhead & VAT excluded)
   - Supplier-specific endorsement closing box
   - Clear simulation disclaimer tagging when in planning mode
"""

import re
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
from src.core.bangla_words import english_to_bangla_digits


# Standard Bengali Fonts
FONT_SUTONNY = "SutonnyMJ"
FONT_NIKOSH = "Nikosh"
FONT_TIMES = "Times New Roman"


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


class StationeryEstimateGenerator:
    """Generates the official stationery procurement estimate document."""

    @staticmethod
    def generate(
        request: ProcurementRequest,
        summary: EstimateSummary,
        output_path: Path,
        committee_members: Optional[List[CommitteeMember]] = None,
    ) -> Path:
        """Create and populate the Legal-format estimate document."""
        doc = docx.Document()
        section = doc.sections[0]

        # 1. Page Setup: Legal paper (8.5" x 14") with verified sample margins
        section.page_width = Pt(612)      # 12240 dxa = 8.5 inches
        section.page_height = Pt(1008)    # 20160 dxa = 14.0 inches
        section.top_margin = Pt(70.9)     # 1418 dxa (~0.98 in)
        section.bottom_margin = Pt(56.7)  # 1134 dxa (~0.79 in)
        section.left_margin = Pt(56.7)    # 1134 dxa (~0.79 in)
        section.right_margin = Pt(42.5)   # 851 dxa (~0.59 in)

        # 2. Subject Paragraph
        subj_raw = request.subject or "KY©dzjx cvwb we`y¨r †K‡›`ªi hvwš¿K msiÿY wefvM-1 Gi `vßwiK Kv‡R e¨env‡ii Rb¨ ‡÷kbvwi gvjvgvj mieivn Kv‡Ri cÖv°jb|"
        if not subj_raw.startswith("welq"):
            subj_raw = f"welq: {subj_raw}"
        subj_text = clean_xml_string(subj_raw)

        p_subj = doc.add_paragraph()
        p_subj.paragraph_format.space_before = Pt(0)
        p_subj.paragraph_format.space_after = Pt(6)
        p_subj.paragraph_format.line_spacing = 1.15
        run_subj = p_subj.add_run(subj_text)
        format_run(run_subj, font_name=FONT_SUTONNY, size_pt=12.0, bold=False)

        # 3. Table 1: 6-Column Estimate Item Schedule
        col_widths = [777, 3469, 946, 1285, 1580, 1673]
        total_rows = 1 + len(summary.items) + 4
        table = doc.add_table(rows=total_rows, cols=6)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_table_borders(table)

        # Header Row
        headers = ["µt bs", "gvjvgv‡ji weeiY", "cwigvY", "GKK", "`i", "‡gvU UvKv"]
        for ci, title in enumerate(headers):
            cell = table.cell(0, ci)
            set_cell_width(cell, col_widths[ci])
            set_cell_margins(cell, top=60, bottom=60, left=60, right=60)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_after = Pt(0)
            run = p.add_run(clean_xml_string(title))
            format_run(run, font_name=FONT_SUTONNY, size_pt=12.0, bold=False)

        # Item Rows
        for idx, item in enumerate(summary.items, start=1):
            row_cells = table.rows[idx].cells

            # 1. SL No.
            cell_sl = row_cells[0]
            set_cell_width(cell_sl, col_widths[0])
            p_sl = cell_sl.paragraphs[0]
            p_sl.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_sl.paragraph_format.space_after = Pt(0)
            run_sl = p_sl.add_run(str(item.serial_no))
            format_run(run_sl, font_name=FONT_TIMES, size_pt=12.0)

            # 2. Description
            cell_desc = row_cells[1]
            set_cell_width(cell_desc, col_widths[1])
            p_desc = cell_desc.paragraphs[0]
            p_desc.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p_desc.paragraph_format.space_after = Pt(0)
            run_desc = p_desc.add_run(clean_xml_string(item.description))
            format_run(run_desc, font_name=FONT_SUTONNY, size_pt=12.0)

            # 3. Quantity
            cell_qty = row_cells[2]
            set_cell_width(cell_qty, col_widths[2])
            p_qty = cell_qty.paragraphs[0]
            p_qty.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_qty.paragraph_format.space_after = Pt(0)
            qty_num = int(item.quantity) if item.quantity == item.quantity.to_integral() else str(item.quantity)
            qty_str = english_to_bangla_digits(qty_num)
            run_qty = p_qty.add_run(clean_xml_string(qty_str))
            format_run(run_qty, font_name=FONT_NIKOSH, size_pt=12.0)

            # 4. Unit
            cell_unit = row_cells[3]
            set_cell_width(cell_unit, col_widths[3])
            p_unit = cell_unit.paragraphs[0]
            p_unit.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_unit.paragraph_format.space_after = Pt(0)
            run_unit = p_unit.add_run(clean_xml_string(item.unit))
            format_run(run_unit, font_name=FONT_SUTONNY, size_pt=12.0)

            # 5. Rate
            cell_rate = row_cells[4]
            set_cell_width(cell_rate, col_widths[4])
            p_rate = cell_rate.paragraphs[0]
            p_rate.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            p_rate.paragraph_format.space_after = Pt(0)
            rate_val = f"{item.base_rate:,.0f}" if item.base_rate == item.base_rate.to_integral() else f"{item.base_rate:,.2f}"
            run_rate = p_rate.add_run(rate_val)
            format_run(run_rate, font_name=FONT_TIMES, size_pt=12.0)

            # 6. Line Total
            cell_tot = row_cells[5]
            set_cell_width(cell_tot, col_widths[5])
            p_tot = cell_tot.paragraphs[0]
            p_tot.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            p_tot.paragraph_format.space_after = Pt(0)
            line_tot_val = f"{item.line_total:,.0f}" if item.line_total == item.line_total.to_integral() else f"{item.line_total:,.2f}"
            run_tot = p_tot.add_run(line_tot_val)
            format_run(run_tot, font_name=FONT_TIMES, size_pt=12.0)

            for c in row_cells:
                set_cell_margins(c, top=40, bottom=40, left=50, right=50)

        # 4 Summary Rows
        calc_rows_data = [
            ("UvKv", f"{summary.subtotal:,.0f}"),
            ("{(wVKv`v‡ii jf¨vsk (10%) + ms¯’vcb e¨q (2%) + AvqKi (5%)}", f"{summary.combined_addition_amount:,.0f}"),
            ("f¨vU (10%)", f"{summary.vat_amount:,.0f}"),
            ("‡gvU", f"{summary.grand_total:,.0f}"),
        ]

        start_summary_idx = 1 + len(summary.items)
        for i, (label, val) in enumerate(calc_rows_data):
            row_idx = start_summary_idx + i
            row = table.rows[row_idx]
            cell_left = row.cells[0]
            for col_idx in range(1, 5):
                cell_left.merge(row.cells[col_idx])
            set_cell_margins(cell_left, top=50, bottom=50, left=80, right=80)
            p_left = cell_left.paragraphs[0]
            p_left.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            p_left.paragraph_format.space_after = Pt(0)
            run_l = p_left.add_run(clean_xml_string(label))
            format_run(run_l, font_name=FONT_SUTONNY, size_pt=12.0, bold=(i == 3))

            cell_right = row.cells[5]
            set_cell_width(cell_right, col_widths[5])
            set_cell_margins(cell_right, top=50, bottom=50, left=50, right=50)
            p_right = cell_right.paragraphs[0]
            p_right.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            p_right.paragraph_format.space_after = Pt(0)
            run_r = p_right.add_run(val)
            format_run(run_r, font_name=FONT_TIMES, size_pt=12.0, bold=(i == 3))

        # 4. Amount in Words Paragraph
        p_words = doc.add_paragraph()
        p_words.paragraph_format.space_before = Pt(8)
        p_words.paragraph_format.space_after = Pt(12)
        run_w_lbl = p_words.add_run("K_vq: ")
        format_run(run_w_lbl, font_name=FONT_SUTONNY, size_pt=12.0, bold=False)
        run_w_txt = p_words.add_run(clean_xml_string(summary.amount_in_words))
        format_run(run_w_txt, font_name=FONT_NIKOSH, size_pt=12.0, bold=False)

        # 5. Table 2: Committee Table
        t2 = doc.add_table(rows=2, cols=4)
        t2.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_table_borders(t2)
        t2_widths = [3005, 2381, 2614, 2615]

        # Row 1: Merged Committee Title
        t2_r1_cell = t2.cell(0, 0)
        for ci in range(1, 4):
            t2_r1_cell.merge(t2.cell(0, ci))
        p_t2_title = t2_r1_cell.paragraphs[0]
        p_t2_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_t2_title.paragraph_format.space_after = Pt(0)
        run_c_title = p_t2_title.add_run("বিনির্দেশ ও প্রাক্কলন কমিটি")
        format_run(run_c_title, font_name=FONT_NIKOSH, size_pt=12.0, bold=True)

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
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_after = Pt(0)
            run = p.add_run(clean_xml_string(default_members[ci]))
            format_run(run, font_name=FONT_SUTONNY, size_pt=11.0)

        p_space = doc.add_paragraph()
        p_space.paragraph_format.space_before = Pt(4)
        p_space.paragraph_format.space_after = Pt(4)

        # 6. Table 3: Proposal, Certification & Approval Table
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
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_after = Pt(0)
            run = p.add_run(clean_xml_string(t3_texts[ci]))
            format_run(run, font_name=FONT_SUTONNY, size_pt=11.0)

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

    @staticmethod
    def generate(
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

        # 4. Table 1: 5-Column Quotation Schedule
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
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_after = Pt(0)
            run = p.add_run(clean_xml_string(title))
            format_run(run, font_name=FONT_SUTONNY, size_pt=12.0)

        # Item Rows
        for idx, item in enumerate(quotation.items, start=1):
            row_cells = table.rows[idx].cells

            # 1. Serial No.
            cell_sl = row_cells[0]
            set_cell_width(cell_sl, col_widths[0])
            p_sl = cell_sl.paragraphs[0]
            p_sl.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_sl.paragraph_format.space_after = Pt(0)
            r_sl = p_sl.add_run(str(item.serial_no))
            format_run(r_sl, font_name=FONT_TIMES, size_pt=12.0)

            # 2. Description
            cell_desc = row_cells[1]
            set_cell_width(cell_desc, col_widths[1])
            p_desc = cell_desc.paragraphs[0]
            p_desc.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p_desc.paragraph_format.space_after = Pt(0)
            r_desc = p_desc.add_run(clean_xml_string(item.description))
            format_run(r_desc, font_name=FONT_SUTONNY, size_pt=12.0)

            # 3. Quantity: Constant '১'
            cell_qty = row_cells[2]
            set_cell_width(cell_qty, col_widths[2])
            p_qty = cell_qty.paragraphs[0]
            p_qty.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_qty.paragraph_format.space_after = Pt(0)
            r_qty = p_qty.add_run("১")
            format_run(r_qty, font_name=FONT_NIKOSH, size_pt=12.0)

            # 4. Unit
            cell_unit = row_cells[3]
            set_cell_width(cell_unit, col_widths[3])
            p_unit = cell_unit.paragraphs[0]
            p_unit.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_unit.paragraph_format.space_after = Pt(0)
            r_unit = p_unit.add_run(clean_xml_string(item.unit))
            format_run(r_unit, font_name=FONT_SUTONNY, size_pt=12.0)

            # 5. Supplier Rate
            cell_rate = row_cells[4]
            set_cell_width(cell_rate, col_widths[4])
            p_rate = cell_rate.paragraphs[0]
            p_rate.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            p_rate.paragraph_format.space_after = Pt(0)
            rate_str = f"{item.supplier_rate:,.0f}" if item.supplier_rate == item.supplier_rate.to_integral() else f"{item.supplier_rate:,.2f}"
            r_rate = p_rate.add_run(rate_str)
            format_run(r_rate, font_name=FONT_TIMES, size_pt=12.0)

            for c in row_cells:
                set_cell_margins(c, top=40, bottom=40, left=50, right=50)

        # Total Row
        total_row_idx = 1 + len(quotation.items)
        tot_row = table.rows[total_row_idx]
        cell_tot_left = tot_row.cells[0]
        for ci in range(1, 4):
            cell_tot_left.merge(tot_row.cells[ci])
        set_cell_margins(cell_tot_left, top=50, bottom=50, left=60, right=60)
        p_t_left = cell_tot_left.paragraphs[0]
        p_t_left.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p_t_left.paragraph_format.space_after = Pt(0)
        r_t_lbl = p_t_left.add_run("‡gvU")
        format_run(r_t_lbl, font_name=FONT_SUTONNY, size_pt=12.0, bold=True)

        cell_tot_right = tot_row.cells[4]
        set_cell_width(cell_tot_right, col_widths[4])
        set_cell_margins(cell_tot_right, top=50, bottom=50, left=50, right=50)
        p_t_right = cell_tot_right.paragraphs[0]
        p_t_right.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p_t_right.paragraph_format.space_after = Pt(0)
        tot_val = f"{quotation.total_amount:,.0f}" if quotation.total_amount == quotation.total_amount.to_integral() else f"{quotation.total_amount:,.2f}"
        r_t_val = p_t_right.add_run(tot_val)
        format_run(r_t_val, font_name=FONT_TIMES, size_pt=12.0, bold=True)

        # 5. Amount in Words
        p_words = doc.add_paragraph()
        p_words.paragraph_format.space_before = Pt(6)
        p_words.paragraph_format.space_after = Pt(4)
        r_w_lbl = p_words.add_run("কথায়: ")
        format_run(r_w_lbl, font_name=FONT_NIKOSH, size_pt=12.0)
        r_w_val = p_words.add_run(clean_xml_string(quotation.amount_in_words))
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
        p_sign = sign_cell.paragraphs[0]
        p_sign.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_sign.paragraph_format.space_after = Pt(0)

        sign_text = StationeryQuotationGenerator.SUPPLIER_SIGNATURES.get(
            quotation.supplier_id, f"c‡ÿ\n{quotation.supplier_name}"
        )
        r_sign = p_sign.add_run(clean_xml_string(sign_text))
        format_run(r_sign, font_name=FONT_SUTONNY, size_pt=12.0)

        output_path.parent.mkdir(parents=True, exist_ok=True)
        doc.save(str(output_path))
        return output_path
