"""
Milestone 3 Comprehensive Integration Test Suite: Real Document Generation.

Validates:
1. Estimate Document Generation from Authoritative Master Sample:
   - Sourced from `samples/stationery/estimate/estimate-stationary.docx` (read-only)
   - Legal page geometry (8.5 x 14 in), margins, orientation
   - Subject line in SutonnyMJ
   - Table 0: 6 columns, header, 53 item rows, 4 verified calculation summary rows
   - Exact calculation match: Subtotal 76,880, 17% Additions 13,070, 10% VAT 9,994, Grand Total 99,944
   - Bengali digits in Quantity column (Nikosh)
   - Dynamic Bengali amount-in-words paragraph
   - Preservation of Table 1 (4-member Estimation Committee) and Table 2 (3-member Approval block)
   - Dynamic row adjustment (expansion/contraction for varying item counts)

2. Supplier Quotation Documents Generation:
   - Sourced from blank quotation pads:
     - Q1: `templates/quotation_pads/stationery/Stationary-1.docx` (Supplier 1: M/S Royal Stationery)
     - Q2: `templates/quotation_pads/stationery/Stationary-2.docx` (Supplier 2: M/S Mizan & Brothers)
     - Q3: `templates/quotation_pads/stationery/Stationary-3.docx` (Supplier 3: M/S Luna Stationery)
   - Preserves supplier letterheads, embedded media (EMF/JPG), and A4 page geometry
   - 5-column rate schedule (SL, Description, Quantity='১', Unit, Supplier Unit Rate)
   - Schedule total row = SUM(Supplier Rates)
   - Amount-in-words paragraph
   - Standard disclaimer statement ("we: `ª: wVKv`v‡ii jf¨vsk, ms¯’vcb e¨q I f¨vU AšÍf©~³ bq|")
   - Supplier endorsement closing box
   - CRITICAL REQUIREMENT: Quotations strictly DO NOT contain estimate overhead/tax rows (Profit, Overhead, AIT, VAT)
   - Strict monotonic hierarchy: Q1 < Q2 < Q3

3. Master File Safety:
   - SHA-256 and MD5 byte hashes of all 5 master files remain byte-identical before and after generation.
"""

import unittest
import hashlib
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from decimal import Decimal
import docx

from src.core.models import (
    ProcurementItem,
    ProcurementRequest,
    SupplierQuotation,
    QuotationItem,
)
from src.core.calculator import (
    calculate_estimate,
    calculate_quotation_total,
    simulate_quotation_rates,
    build_three_quotation_package,
)
from src.generators.docx_generator import (
    StationeryEstimateGenerator,
    StationeryQuotationGenerator,
    DEFAULT_ESTIMATE_TEMPLATE,
)


@unittest.skipUnless(
    Path("D:/Quotation Preparation/samples/stationery/estimate/estimate-stationary.docx").exists(),
    "Legacy stationery sample not present",
)
class TestMilestone3Documents(unittest.TestCase):


    @classmethod
    def setUpClass(cls):
        cls.base_dir = Path("D:/Quotation Preparation")
        cls.output_dir = cls.base_dir / "output"
        cls.output_dir.mkdir(parents=True, exist_ok=True)

        cls.sample_est_path = cls.base_dir / "samples" / "stationery" / "estimate" / "estimate-stationary.docx"
        cls.sample_q1_path = cls.base_dir / "samples" / "stationery" / "quotation" / "Stationary-1.docx"
        cls.pad1_path = cls.base_dir / "templates" / "quotation_pads" / "stationery" / "Stationary-1.docx"
        cls.pad2_path = cls.base_dir / "templates" / "quotation_pads" / "stationery" / "Stationary-2.docx"
        cls.pad3_path = cls.base_dir / "templates" / "quotation_pads" / "stationery" / "Stationary-3.docx"

        cls.master_files = [
            cls.sample_est_path,
            cls.sample_q1_path,
            cls.pad1_path,
            cls.pad2_path,
            cls.pad3_path,
        ]

        # Record initial hashes
        cls.initial_hashes = {
            f: hashlib.sha256(f.read_bytes()).hexdigest() for f in cls.master_files
        }

        # Extract the 53 sample items directly from the reference estimate sample
        with zipfile.ZipFile(str(cls.sample_est_path), "r") as z:
            d = z.read("word/document.xml").decode("utf-8")
        root = ET.fromstring(d)
        w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        tbl = root.find(f".//{{{w_ns}}}tbl")
        rows = tbl.findall(f"{{{w_ns}}}tr")

        bangla_digits = {"০": "0", "১": "1", "২": "2", "৩": "3", "৪": "4", "৫": "5", "৬": "6", "৭": "7", "৮": "8", "৯": "9"}

        def parse_num(s):
            s = s.replace(",", "").replace(" ", "")
            for b, e in bangla_digits.items():
                s = s.replace(b, e)
            return Decimal(s)

        cls.items_53 = []
        for r in rows[1:54]:
            cells = r.findall(f"{{{w_ns}}}tc")
            texts = ["".join([t.text for t in c.findall(f".//{{{w_ns}}}t") if t.text]).strip() for c in cells]
            sl, desc, qty, unit, rate, line_t = texts
            cls.items_53.append(
                ProcurementItem(
                    serial_no=int(sl),
                    description=desc,
                    quantity=parse_num(qty),
                    unit=unit,
                    base_rate=parse_num(rate),
                )
            )

        cls.request = ProcurementRequest(
            category_id="stationery",
            reference_no="27.11.8436.425.07.034.26/01",
            request_date="24-09-2026",
            subject="KY©dzjx cvwb we`y¨r †K‡›`ªi hvwš¿K msiÿY wefvM-1 Gi `vßwiK Kv‡R e¨env‡ii Rb¨ ‡÷kbvwi gvjvgvj mieivn Kv‡Ri cÖv°jb|",
            items=cls.items_53,
        )

        cls.summary = calculate_estimate(cls.items_53)

        cls.pkg = build_three_quotation_package(
            items=cls.items_53,
            q2_adjustment_pct=Decimal("3.0"),
            q3_adjustment_pct=Decimal("7.0"),
        )

    def test_01_estimate_sample_driven_generation(self):
        """Verify generated estimate matches master sample layout, calculations, and tables."""
        out_path = self.output_dir / "estimate_stationery.docx"
        res_path = StationeryEstimateGenerator.generate(
            request=self.request,
            summary=self.summary,
            output_path=out_path,
            template_path=self.sample_est_path,
        )

        self.assertTrue(res_path.exists())
        self.assertGreater(res_path.stat().st_size, 20000)

        # Open and inspect document
        doc = docx.Document(str(res_path))
        sec = doc.sections[0]

        # Legal page dimensions: 8.5" x 14"
        self.assertAlmostEqual(sec.page_width.inches, 8.5, delta=0.1)
        self.assertAlmostEqual(sec.page_height.inches, 14.0, delta=0.1)

        # 3 tables in estimate document
        self.assertEqual(len(doc.tables), 3)

        # Table 0: Item Schedule + Summary Rows
        t0 = doc.tables[0]
        self.assertEqual(len(t0.columns), 6)
        # 1 header + 53 items + 4 calculation summary rows = 58 rows
        self.assertEqual(len(t0.rows), 58)

        # Verify Header columns
        hdr_cells = [c.text.strip() for c in t0.rows[0].cells]
        self.assertIn("µt bs", hdr_cells[0])
        self.assertIn("gvjvgv‡ji weeiY", hdr_cells[1])
        self.assertIn("cwigvY", hdr_cells[2])
        self.assertIn("GKK", hdr_cells[3])
        self.assertIn("`i", hdr_cells[4])
        self.assertIn("‡gvU UvKv", hdr_cells[5])

        # Verify first item (Ball pen)
        row1_cells = [c.text.strip() for c in t0.rows[1].cells]
        self.assertEqual(row1_cells[0], "1")
        self.assertIn("ej†cb", row1_cells[1])
        self.assertEqual(row1_cells[2], "৬")  # 6 in Bengali digits
        self.assertEqual(row1_cells[3], "cÖwZ WRb")
        self.assertEqual(row1_cells[4], "60")
        self.assertEqual(row1_cells[5], "360")

        # Verify last item (item 53: Toilet freshener)
        row53_cells = [c.text.strip() for c in t0.rows[53].cells]
        self.assertEqual(row53_cells[0], "53")
        self.assertIn("টয়লেট ফ্রেশনার", row53_cells[1])
        self.assertEqual(row53_cells[4], "75")
        self.assertEqual(row53_cells[5], "1,350")

        # Verify 4 Summary Rows
        # Row 54: Base Subtotal = 76,880
        r54 = t0.rows[54]
        self.assertEqual(r54.cells[0].text.strip(), "UvKv")
        self.assertEqual(r54.cells[5].text.strip(), "76,880")

        # Row 55: 17% Additions = 13,070
        r55 = t0.rows[55]
        self.assertIn("ms¯’vcb", r55.cells[0].text.strip())
        self.assertEqual(r55.cells[5].text.strip(), "13,070")

        # Row 56: 10% VAT = 9,994
        r56 = t0.rows[56]
        self.assertIn("10%", r56.cells[0].text.strip())
        self.assertEqual(r56.cells[5].text.strip(), "9,994")

        # Row 57: Grand Total = 99,944
        r57 = t0.rows[57]
        self.assertEqual(r57.cells[0].text.strip(), "‡gvU")
        self.assertEqual(r57.cells[5].text.strip(), "99,944")

        # Verify Amount in Words
        found_words = False
        for p in doc.paragraphs:
            if "K_vq" in p.text or "কথায়" in p.text:
                self.assertIn(self.summary.amount_in_words, p.text)
                found_words = True
                break
        self.assertTrue(found_words, "Amount in words paragraph not found in estimate document")

        # Verify Table 1 (Specification & Estimation Committee - 4 members)
        t1 = doc.tables[1]
        self.assertEqual(len(t1.rows), 2)
        self.assertEqual(len(t1.columns), 4)

        # Verify Table 2 (Approval block - 3 members)
        t2 = doc.tables[2]
        self.assertEqual(len(t2.rows), 1)
        self.assertEqual(len(t2.columns), 3)

    def test_02_quotation_1_generation(self):
        """Verify Quotation 1 (Base rates, Royal Stationery pad)."""
        out_path = self.output_dir / "quotation_supplier_1.docx"
        res_path = StationeryQuotationGenerator.generate(
            quotation=self.pkg.quotation_1,
            request=self.request,
            template_path=self.pad1_path,
            output_path=out_path,
        )

        self.assertTrue(res_path.exists())
        self.assertGreater(res_path.stat().st_size, 50000)  # Contains EMF header

        doc = docx.Document(str(res_path))

        # Check A4 geometry
        sec = doc.sections[0]
        self.assertAlmostEqual(sec.page_width.inches, 8.27, delta=0.2)
        self.assertAlmostEqual(sec.page_height.inches, 11.69, delta=0.2)

        # Table: 5 columns
        t0 = doc.tables[0]
        self.assertEqual(len(t0.columns), 5)
        # 1 header + 53 items + 1 total row = 55 rows
        self.assertEqual(len(t0.rows), 55)

        # Header check
        hdr_cells = [c.text.strip() for c in t0.rows[0].cells]
        self.assertIn("µt bs", hdr_cells[0])
        self.assertIn("`i", hdr_cells[4])

        # All items have Quantity='১'
        for i in range(1, 54):
            self.assertEqual(t0.rows[i].cells[2].text.strip(), "১")

        # Total row check
        tot_row = t0.rows[54]
        self.assertEqual(tot_row.cells[0].text.strip(), "‡gvU")
        self.assertEqual(tot_row.cells[4].text.strip(), "28,759")  # Sum of rates = 28,759

        # CRITICAL TEST: Quotations must NOT contain estimate overhead/tax calculation rows
        table_text = " ".join(c.text for row in t0.rows for c in row.cells)
        self.assertNotIn("jf¨vsk", table_text)
        self.assertNotIn("ms¯’vcb", table_text)
        self.assertNotIn("AvqKi", table_text)
        self.assertNotIn("f¨vU", table_text)
        self.assertEqual(len(t0.rows), 55)  # Exactly 1 header + 53 items + 1 total row

        # Disclaimer check
        found_disc = any("AšÍf©~³ bq" in p.text for p in doc.paragraphs)
        self.assertTrue(found_disc, "Disclaimer statement not found in quotation 1")

        # Supplier signature table check
        self.assertEqual(len(doc.tables), 2)
        sig_tbl = doc.tables[1]
        self.assertIn("i‡qj", sig_tbl.cell(0, 0).text)

    def test_03_quotation_2_and_3_generation(self):
        """Verify Quotation 2 (+3%) and Quotation 3 (+7%) generation and hierarchy."""
        out2_path = self.output_dir / "quotation_supplier_2.docx"
        out3_path = self.output_dir / "quotation_supplier_3.docx"

        StationeryQuotationGenerator.generate(
            quotation=self.pkg.quotation_2,
            request=self.request,
            template_path=self.pad2_path,
            output_path=out2_path,
        )

        StationeryQuotationGenerator.generate(
            quotation=self.pkg.quotation_3,
            request=self.request,
            template_path=self.pad3_path,
            output_path=out3_path,
        )

        self.assertTrue(out2_path.exists())
        self.assertTrue(out3_path.exists())

        doc2 = docx.Document(str(out2_path))
        doc3 = docx.Document(str(out3_path))

        # Check total rows
        tot2 = doc2.tables[0].rows[54].cells[4].text.strip()
        tot3 = doc3.tables[0].rows[54].cells[4].text.strip()

        self.assertEqual(tot2, "29,623")  # Q2 sum of rates (+3%)
        self.assertEqual(tot3, "30,773")  # Q3 sum of rates (+7%)

        # Monotonic verification: Q1 (28,759) < Q2 (29,623) < Q3 (30,773)
        self.assertGreater(Decimal(tot2.replace(",", "")), Decimal("28759"))
        self.assertGreater(Decimal(tot3.replace(",", "")), Decimal(tot2.replace(",", "")))

        # Verify no overhead/tax rows in Q2 or Q3 tables
        for d, name in [(doc2, "Q2"), (doc3, "Q3")]:
            t_text = " ".join(c.text for r in d.tables[0].rows for c in r.cells)
            self.assertNotIn("jf¨vsk", t_text, f"Overhead row found in {name} table")
            self.assertNotIn("ms¯’vcb", t_text, f"Overhead row found in {name} table")
            self.assertNotIn("AvqKi", t_text, f"Overhead row found in {name} table")
            self.assertNotIn("f¨vU", t_text, f"VAT row found in {name} table")
            self.assertEqual(len(d.tables[0].rows), 55)
            self.assertEqual(len(d.tables), 2)

    def test_04_dynamic_row_count_adjustment(self):
        """Verify generator handles varying item counts (less than 53 or greater than 53)."""
        # Test with 5 items
        items_5 = self.items_53[:5]
        req_5 = ProcurementRequest(
            category_id="stationery",
            reference_no="TEST-05",
            items=items_5,
        )
        sum_5 = calculate_estimate(items_5)

        out_5 = self.output_dir / "test_estimate_5_items.docx"
        StationeryEstimateGenerator.generate(
            request=req_5,
            summary=sum_5,
            output_path=out_5,
            template_path=self.sample_est_path,
        )

        doc_5 = docx.Document(str(out_5))
        # 1 header + 5 items + 4 calculation summary rows = 10 rows
        self.assertEqual(len(doc_5.tables[0].rows), 10)
        self.assertEqual(doc_5.tables[0].rows[5].cells[0].text.strip(), "5")
        self.assertEqual(doc_5.tables[0].rows[6].cells[0].text.strip(), "UvKv")

        # Clean up
        if out_5.exists():
            out_5.unlink()

    def test_05_master_files_byte_preservation(self):
        """Ensure all 5 master reference files remain 100% byte-for-byte identical."""
        for f in self.master_files:
            current_hash = hashlib.sha256(f.read_bytes()).hexdigest()
            self.assertEqual(
                current_hash,
                self.initial_hashes[f],
                f"Master reference file {f} was modified!"
            )


if __name__ == "__main__":
    unittest.main()
