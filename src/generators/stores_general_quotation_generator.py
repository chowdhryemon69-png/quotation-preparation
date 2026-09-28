"""
Stores General Quotation Generator Module.

Generates official Supplier Quotation DOCXs for Stores -> General:
- Quotation 1 (using Q-1.docx) -> Quotation_1.docx
- Quotation 2 (using Q-2.docx) -> Quotation_2.docx
- Quotation 3 (using Q-3.docx) -> Quotation_3.docx

Features:
- Preserves master quotation pad letterheads, addressing to Executive Engineer,
  memo/reference numbers, VAT exclusion notes, and signature blocks.
- Updates the Quotation Date dynamically from the application's procurement Date field.
- Updates the Subject line dynamically with the procurement title/scope.
- Replaces the placeholder 44-row table completely with a new 7-column quotation table:
  Col 0: Sl. No. (0.41 in)
  Col 1: Description of Item (1.23 in)
  Col 2: Technical Specification (2.60 in)
  Col 3: Qty (0.56 in)
  Col 4: Unit (0.48 in)
  Col 5: Rate (BDT) (0.69 in)
  Col 6: Cost (BDT) (0.82 in) = Quantity × Quotation Unit Rate
- Populates Total row with sum of all item costs.
- Uses centralized pricing engine ensuring:
  Quotation 1 (L1) < Quotation 2 < Quotation 3 strictly for all items,
  with all three quotation rates different from the Estimate rate.
- Preserves layout, margins, orientation, and Times New Roman fonts.
"""

import copy
import re
from pathlib import Path
from decimal import Decimal
from datetime import datetime
from typing import Optional, Dict, Any, List

import docx
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

from src.core.models import ProcurementItem, ProcurementRecord
from src.core.pricing_engine import calculate_quotation_item_rates
from src.core.template_resolver import get_quotation_pad, get_quotation_template, find_template_file


# 7-column widths in dxa (total table width: 9,767 dxa / 6.78 in, matching master pads)
COL_WIDTHS_DXA = [372110, 1127760, 2376105, 509270, 438785, 628015, 750000]
COL_HEADERS = [
    "Sl. No.",
    "Description of Item",
    "Technical Specification",
    "Qty",
    "Unit",
    "Rate (BDT)",
    "Cost (BDT)",
]


def clean_xml_string(s: Any) -> str:
    """Sanitize strings to ensure strict XML 1.0 character validity."""
    if not s:
        return ""
    return re.sub(r"[^\x09\x0A\x0D\x20-\uD7FF\uE000-\uFFFD]", "", str(s))


def format_bdt_amount(amount: Decimal) -> str:
    """
    Format decimal amount in South Asian / Bangladeshi comma notation.
    """
    if amount == amount.to_integral():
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
    else:
        # Fractional rate
        int_part = int(amount)
        frac_part = f"{amount:.2f}".split(".")[1]
        s = str(int_part)
        if len(s) <= 3:
            int_str = s
        else:
            last3 = s[-3:]
            rem = s[:-3]
            groups = []
            while len(rem) > 2:
                groups.append(rem[-2:])
                rem = rem[:-2]
            if rem:
                groups.append(rem)
            int_str = ",".join(reversed(groups)) + "," + last3
        return f"{int_str}.{frac_part}"


def format_quotation_date(date_str: str) -> str:
    """Format date string into DD.MM.YYYY format matching quotation pads."""
    clean_d = date_str.strip()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y"):
        try:
            dt = datetime.strptime(clean_d, fmt)
            return dt.strftime("%d.%m.%Y")
        except ValueError:
            pass
    return clean_d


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
    """Set single-line text into a cell, removing any extra paragraphs."""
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
    align=WD_ALIGN_PARAGRAPH.LEFT,
):
    """Set multi-line text into a cell, preserving line breaks."""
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


def extract_procurement_scope(title: str) -> str:
    """
    Extract the core procurement scope from a title string.
    Example:
        'Official Cost Estimate for "Procurement of Paints, Thinner, etc. for MMD1."'
        -> 'Procurement of Paints, Thinner, etc. for MMD1.'
        'Tender for "Procurement of Computer Equipment"'
        -> 'Procurement of Computer Equipment'
    """
    m = re.search(r'["\u201c\u201d]([^"\u201c\u201d]+)["\u201c\u201d]', title)
    if m:
        return m.group(1).strip()
    t = re.sub(
        r"^(subject\s*:\s*|official\s+cost\s+estimate\s+for\s*|tender\s+for\s*|quotation\s+for\s*)",
        "",
        title,
        flags=re.IGNORECASE,
    ).strip()
    return t.strip(' "“”\'`')


class StoresGeneralQuotationGenerator:
    """
    Generates Supplier Quotations (Quotation 1, 2, 3) for Stores -> General procurement.
    Layout authorities: `samples/quotation/stores/general/Q-1.docx`, `Q-2.docx`, `Q-3.docx`.
    """

    @classmethod
    def resolve_template(
        cls, variant: int, template_path: Optional[Path] = None
    ) -> Path:
        """Resolve the blank quotation pad for the given variant (1, 2, or 3)."""
        if template_path:
            p = Path(template_path)
            if p.exists():
                return p
            raise FileNotFoundError(
                f"Specified Quotation template not found: {template_path}"
            )

        pad = get_quotation_pad("Stores", "General", variant)
        if pad and pad.exists():
            return pad

        tpl_dir = get_quotation_template("Stores", "General")
        raise FileNotFoundError(
            f"Quotation pad for variant {variant} (e.g. Q-{variant}.docx) not found in:\n\n{tpl_dir}\n\n"
            "Please ensure reference sample quotation pads exist in this directory."
        )

    @classmethod
    def update_quotation_date(cls, doc: docx.Document, procurement_date: str):
        """
        Update quotation date in the pad from the application's procurement Date field.
        Preserves exact run formatting, spacing, memo/ref numbers, and styling.
        """
        if not procurement_date:
            return
        fmt_date = format_quotation_date(procurement_date)
        date_regex = re.compile(r"\b\d{2}[./-]\d{2}[./-]\d{4}\b|\b\d{4}[./-]\d{2}[./-]\d{2}\b")

        for p in doc.paragraphs:
            if "date:" in p.text.lower():
                # Check individual runs first to preserve run-level formatting
                updated = False
                for r in p.runs:
                    if date_regex.search(r.text):
                        r.text = date_regex.sub(fmt_date, r.text)
                        updated = True
                        break
                if updated:
                    return
                # Fallback if date is split across runs
                if date_regex.search(p.text):
                    p.text = date_regex.sub(fmt_date, p.text)
                    return

    @classmethod
    def update_subject_paragraph(
        cls, doc: docx.Document, variant: int, procurement_title: str
    ):
        """
        Locate and update the Subject paragraph with the procurement title/scope.
        Preserves pad styling:
        - Variant 1 (Q-1): Sub: Quotation for “{scope}”. (10pt)
        - Variant 2 (Q-2) & 3 (Q-3): Subject: Quotation for {scope}. (13pt bold)
        """
        scope = extract_procurement_scope(procurement_title)
        if not scope.endswith("."):
            scope_with_dot = scope + "."
        else:
            scope_with_dot = scope

        target_p = None
        for p in doc.paragraphs:
            text_lower = p.text.lower()
            if "quotation for" in text_lower or (
                "quotation" in text_lower and ("sub:" in text_lower or "subject:" in text_lower)
            ):
                target_p = p
                break

        if target_p is None:
            # Fallback: look for any paragraph with 'sub:' or 'subject:'
            for p in doc.paragraphs:
                if p.text.strip().lower().startswith(("sub:", "subject:")):
                    target_p = p
                    break

        if target_p is not None:
            target_p.text = ""
            if variant == 1:
                # Q-1 style
                r = target_p.add_run(f"Sub: Quotation for \u201c{scope.rstrip('.')}\u201d.")
                format_run(r, font_name="Times New Roman", size_pt=10.0, bold=False)
            else:
                # Q-2 & Q-3 style
                r = target_p.add_run(f"Subject: Quotation for {scope_with_dot}")
                format_run(r, font_name="Times New Roman", size_pt=13.0, bold=True)

    @classmethod
    def replace_quotation_table(
        cls,
        doc: docx.Document,
        items: List[ProcurementItem],
        variant: int,
    ):
        """
        Remove the placeholder table completely from the document XML and
        insert a brand new 7-column quotation table with items, variant rates,
        Cost (BDT) = Quantity × Quotation Unit Rate, and a final Total row.
        """
        body = doc._body._element
        if not doc.tables:
            raise ValueError("No table found in quotation pad to replace.")

        old_tbl = doc.tables[0]
        old_idx = body.index(old_tbl._element)

        # Create new table matching item count (+ 1 header row + 1 Total row)
        num_items = len(items)
        new_tbl = doc.add_table(rows=num_items + 2, cols=7)

        # Copy table properties (borders, margins, alignment) from old table
        new_tbl._tbl.remove(new_tbl._tbl.tblPr)
        new_tbl._tbl.insert(0, copy.deepcopy(old_tbl._tbl.tblPr))

        # 1. Set Header Row (Row 0)
        hdr_row = new_tbl.rows[0]
        # Repeat header on new pages
        trPr = hdr_row._tr.get_or_add_trPr()
        trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))

        for c_idx, h_text in enumerate(COL_HEADERS):
            cell = hdr_row.cells[c_idx]
            cell.width = COL_WIDTHS_DXA[c_idx]
            set_cell_clean_text(
                cell,
                h_text,
                font_name="Times New Roman",
                size_pt=10.0,
                bold=True,
                align=WD_ALIGN_PARAGRAPH.CENTER,
            )

        # 2. Populate Item Data Rows
        line_costs: List[int] = []
        for r_idx, item in enumerate(items, start=1):
            row = new_tbl.rows[r_idx]
            # Set cantSplit so rows don't break across page splits awkwardly
            r_trPr = row._tr.get_or_add_trPr()
            r_trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))

            # Calculate deterministic variant rate
            r1, r2, r3 = calculate_quotation_item_rates(item.base_rate)
            v_rate = r1 if variant == 1 else (r2 if variant == 2 else r3)
            item_cost = int(round(item.quantity * v_rate))
            line_costs.append(item_cost)

            # Col 0: Sl. No.
            row.cells[0].width = COL_WIDTHS_DXA[0]
            set_cell_clean_text(
                row.cells[0],
                str(item.serial_no),
                font_name="Times New Roman",
                size_pt=10.0,
                align=WD_ALIGN_PARAGRAPH.CENTER,
            )

            # Col 1: Description of Item
            row.cells[1].width = COL_WIDTHS_DXA[1]
            set_cell_clean_text(
                row.cells[1],
                item.description,
                font_name="Times New Roman",
                size_pt=10.0,
                align=WD_ALIGN_PARAGRAPH.CENTER,
            )

            # Col 2: Technical Specification
            row.cells[2].width = COL_WIDTHS_DXA[2]
            set_cell_multiline_text(
                row.cells[2],
                item.specification or "",
                font_name="Times New Roman",
                size_pt=10.0,
                align=WD_ALIGN_PARAGRAPH.JUSTIFY if variant == 1 else WD_ALIGN_PARAGRAPH.LEFT,
            )

            # Col 3: Qty
            row.cells[3].width = COL_WIDTHS_DXA[3]
            qty_str = (
                f"{item.quantity:g}"
                if isinstance(item.quantity, Decimal)
                else str(item.quantity)
            )
            set_cell_clean_text(
                row.cells[3],
                qty_str,
                font_name="Times New Roman",
                size_pt=10.0,
                align=WD_ALIGN_PARAGRAPH.CENTER,
            )

            # Col 4: Unit
            row.cells[4].width = COL_WIDTHS_DXA[4]
            set_cell_clean_text(
                row.cells[4],
                item.unit,
                font_name="Times New Roman",
                size_pt=10.0,
                align=WD_ALIGN_PARAGRAPH.CENTER,
            )

            # Col 5: Rate (BDT)
            row.cells[5].width = COL_WIDTHS_DXA[5]
            set_cell_clean_text(
                row.cells[5],
                format_bdt_amount(v_rate),
                font_name="Times New Roman",
                size_pt=10.0,
                align=WD_ALIGN_PARAGRAPH.CENTER,
            )

            # Col 6: Cost (BDT)
            row.cells[6].width = COL_WIDTHS_DXA[6]
            set_cell_clean_text(
                row.cells[6],
                format_bdt_amount(Decimal(item_cost)),
                font_name="Times New Roman",
                size_pt=10.0,
                align=WD_ALIGN_PARAGRAPH.CENTER,
            )

        # 3. Populate Total Row (Row num_items + 1)
        total_row = new_tbl.rows[num_items + 1]
        t_trPr = total_row._tr.get_or_add_trPr()
        t_trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))

        # Merge cells 0 through 5 for the "Total" label
        c0 = total_row.cells[0]
        c5 = total_row.cells[5]
        merged_c = c0.merge(c5)
        set_cell_clean_text(
            merged_c,
            "Total",
            font_name="Times New Roman",
            size_pt=10.0,
            bold=True,
            align=WD_ALIGN_PARAGRAPH.CENTER,
        )

        # Total Cost in Col 6
        total_sum = sum(line_costs)
        total_row.cells[6].width = COL_WIDTHS_DXA[6]
        set_cell_clean_text(
            total_row.cells[6],
            format_bdt_amount(Decimal(total_sum)),
            font_name="Times New Roman",
            size_pt=10.0,
            bold=True,
            align=WD_ALIGN_PARAGRAPH.CENTER,
        )

        # Insert new table into XML body at the exact position of old table
        body.insert(old_idx, new_tbl._element)
        # Completely remove the placeholder table
        body.remove(old_tbl._element)

    @classmethod
    def generate(
        cls,
        record: ProcurementRecord,
        variant: int,
        output_path: Path,
        template_path: Optional[Path] = None,
    ) -> Path:
        """
        Generate a single Supplier Quotation DOCX (variant 1, 2, or 3).
        """
        if variant not in (1, 2, 3):
            raise ValueError(f"Invalid quotation variant: {variant}. Expected 1, 2, or 3.")

        tmpl = cls.resolve_template(variant, template_path)
        doc = docx.Document(str(tmpl))

        # 1. Update Quotation Date from procurement record Date
        cls.update_quotation_date(doc, record.date)

        # 2. Update Subject line
        cls.update_subject_paragraph(doc, variant, record.title)

        # 3. Replace placeholder table with dynamic 7-column quotation table (including Cost and Total)
        cls.replace_quotation_table(doc, record.items, variant)

        # 4. Save to output path
        out_file = Path(output_path)
        out_file.parent.mkdir(parents=True, exist_ok=True)
        doc.save(str(out_file))
        return out_file

    @classmethod
    def generate_all(
        cls,
        record: ProcurementRecord,
        output_dir: Path,
    ) -> Dict[str, Path]:
        """
        Generate Quotation 1, 2, and 3 cleanly into the target directory.
        Outputs strictly:
            output_dir / "Quotation_1.docx"
            output_dir / "Quotation_2.docx"
            output_dir / "Quotation_3.docx"
        """
        out_dir = Path(output_dir)
        out_dir.mkdir(parents=True, exist_ok=True)

        q1_path = cls.generate(record, 1, out_dir / "Quotation_1.docx")
        q2_path = cls.generate(record, 2, out_dir / "Quotation_2.docx")
        q3_path = cls.generate(record, 3, out_dir / "Quotation_3.docx")

        return {
            "quotation_1": q1_path,
            "quotation_2": q2_path,
            "quotation_3": q3_path,
        }
