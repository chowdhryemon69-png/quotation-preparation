"""
Unit tests for General Supply Document Generation (Stores -> General).

Verifies:
1. Valid procurement record generates Estimate DOCX.
2. Generated estimate contains correct number of item rows (e.g. 14, 5, 20).
3. Descriptions, specifications, units, quantities, rates, and line totals transferred correctly.
4. Base value, Contractor Profit (10%), Overhead (2%), AIT (5%), VAT (10%), and Grand Total are accurate.
5. Amount in words is accurate (English words for both Estimate and Quotations).
6. Madina quotation is generated with base procurement total only (no estimate overhead/VAT rows).
7. Rumi quotation is generated with base procurement total only (no estimate overhead/VAT rows).
8. Master sample DOCX files remain 100% untouched.
9. Dynamic row expansion/contraction works cleanly for arbitrary item counts.
"""

import hashlib
import tempfile
import unittest
from pathlib import Path
from decimal import Decimal
import docx

from src.core.models import ProcurementItem, ProcurementRecord
from src.core.calculator import calculate_estimate
from src.core.draft_storage import load_draft
from src.generators.general_supply_generator import (
    GeneralSupplyEstimateGenerator,
    MadinaQuotationGenerator,
    RumiQuotationGenerator,
    generate_general_supply_documents,
    DEFAULT_ESTIMATE_TEMPLATE,
    DEFAULT_MADINA_TEMPLATE,
    DEFAULT_RUMI_TEMPLATE,
    format_bdt_amount,
)


def get_file_md5(path: Path) -> str:
    hasher = hashlib.md5()
    with open(path, "rb") as f:
        hasher.update(f.read())
    return hasher.hexdigest()


@unittest.skipUnless(
    DEFAULT_MADINA_TEMPLATE.exists(),
    "Legacy General Supply Madina template not present",
)
class TestGeneralSupplyGenerator(unittest.TestCase):

    """Test suite for General Supply estimate and quotation DOCX generation."""

    @classmethod
    def setUpClass(cls):
        # Record MD5 hashes of master sample files to guarantee zero modification
        cls.est_md5 = get_file_md5(DEFAULT_ESTIMATE_TEMPLATE)
        cls.madina_md5 = get_file_md5(DEFAULT_MADINA_TEMPLATE)
        cls.rumi_md5 = get_file_md5(DEFAULT_RUMI_TEMPLATE)

    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.output_dir = Path(self.temp_dir.name)

    def tearDown(self):
        self.temp_dir.cleanup()

    @classmethod
    def tearDownClass(cls):
        # Verify master sample files were NEVER modified
        assert get_file_md5(DEFAULT_ESTIMATE_TEMPLATE) == cls.est_md5, "Master estimate file was altered!"
        assert get_file_md5(DEFAULT_MADINA_TEMPLATE) == cls.madina_md5, "Master Madina file was altered!"
        assert get_file_md5(DEFAULT_RUMI_TEMPLATE) == cls.rumi_md5, "Master Rumi file was altered!"

    def test_bdt_formatting(self):
        self.assertEqual(format_bdt_amount(Decimal("540")), "540")
        self.assertEqual(format_bdt_amount(Decimal("19656")), "19,656")
        self.assertEqual(format_bdt_amount(Decimal("204903")), "2,04,903")
        self.assertEqual(format_bdt_amount(Decimal("298093")), "2,98,093")
        self.assertEqual(format_bdt_amount(Decimal("1000000")), "10,00,000")

    def test_generate_14_items_general_supply_estimate(self):
        seed_path = Path("D:/Quotation Preparation/data/drafts/general_supply_14_items.json")
        record = load_draft(seed_path)
        summary = calculate_estimate(record.items)

        est_out = self.output_dir / "Test_Estimate.docx"
        GeneralSupplyEstimateGenerator.generate(record, summary, est_out)
        self.assertTrue(est_out.exists())

        doc = docx.Document(str(est_out))
        # 1. Subject paragraph
        self.assertIn("Official Cost Estimate", doc.paragraphs[0].text)

        # 2. Table structure: 1 Header + 14 items + 4 summary = 19 rows
        t0 = doc.tables[0]
        self.assertEqual(len(t0.rows), 19)

        # 3. Item row 1
        r1_cells = [c.text.strip().replace("\n", " ") for c in t0.rows[1].cells]
        self.assertEqual(r1_cells[0], "1")
        self.assertEqual(r1_cells[1], "Enamel Paint")
        self.assertIn("Color: White", r1_cells[2])
        self.assertEqual(r1_cells[3], "Litre")
        self.assertEqual(r1_cells[4], "36.4")
        self.assertEqual(r1_cells[5], "540")
        self.assertEqual(r1_cells[6], "19,656")

        # 4. Item row 10 (Red Oxide Primer)
        r10_cells = [c.text.strip().replace("\n", " ") for c in t0.rows[10].cells]
        self.assertEqual(r10_cells[0], "10")
        self.assertEqual(r10_cells[1], "Red Oxide Primer")
        self.assertEqual(r10_cells[3], "Litre")
        self.assertEqual(r10_cells[4], "109.2")
        self.assertEqual(r10_cells[5], "400")
        self.assertEqual(r10_cells[6], "43,680")

        # 5. Summary rows
        # Row 15: Total (Base Value = 204,903)
        self.assertEqual(t0.rows[15].cells[0].text.strip(), "Total")
        self.assertEqual(t0.rows[15].cells[6].text.strip(), "2,04,903")

        # Row 16: Contractor's profit (10%) + Overhead (2%) + AIT (5%) = 34,833
        self.assertIn("Contractor's profit (10%)", t0.rows[16].cells[0].text)
        self.assertEqual(t0.rows[16].cells[6].text.strip(), "34,833")

        # Row 17: VAT (10% on Grand Total) = 26,637
        self.assertIn("VAT (10%", t0.rows[17].cells[0].text)
        self.assertEqual(t0.rows[17].cells[6].text.strip(), "26,637")

        # Row 18: Grand Total = 266,374
        self.assertEqual(t0.rows[18].cells[0].text.strip(), "Grand Total")
        self.assertEqual(t0.rows[18].cells[6].text.strip(), "2,66,374")

        # 6. Amount in Words
        words_p = [p.text for p in doc.paragraphs if "in words:" in p.text.lower()]
        self.assertTrue(len(words_p) > 0)
        self.assertIn("Two Lakh Sixty-Six Thousand Three Hundred Seventy-Four Taka Only", words_p[0])

        # 7. Committee and Approval blocks
        self.assertEqual(len(doc.tables), 3)
        self.assertEqual(len(doc.tables[1].rows), 2)
        self.assertEqual(len(doc.tables[2].rows), 1)

    def test_generate_madina_quotation(self):
        seed_path = Path("D:/Quotation Preparation/data/drafts/general_supply_14_items.json")
        record = load_draft(seed_path)
        summary = calculate_estimate(record.items)

        madina_out = self.output_dir / "Test_Madina.docx"
        MadinaQuotationGenerator.generate(record, summary, madina_out)
        self.assertTrue(madina_out.exists())

        doc = docx.Document(str(madina_out))
        # 1. P1 Date updated
        self.assertIn("24-09-2026", doc.paragraphs[1].text)

        # 2. Table: 1 Header + 14 items + 1 Total = 16 rows
        t0 = doc.tables[0]
        self.assertEqual(len(t0.rows), 16)

        # Row 1 check
        r1 = [c.text.strip().replace("\n", " ") for c in t0.rows[1].cells]
        self.assertEqual(r1[0], "1")
        self.assertEqual(r1[1], "Enamel Paint")
        self.assertEqual(r1[3], "36.4")
        self.assertEqual(r1[4], "Litre")
        self.assertEqual(r1[5], "540")
        self.assertEqual(r1[6], "19,656")

        # Total row check: MUST equal Base Value only (2,04,903)
        last_row = [c.text.strip().replace("\n", " ") for c in t0.rows[-1].cells]
        self.assertEqual(last_row[0], "Total")
        self.assertEqual(last_row[6], "2,04,903")

        # Ensure NO estimate overhead/VAT rows exist
        all_row_texts = [cell.text for row in t0.rows for cell in row.cells]
        self.assertFalse(any("Contractor's profit" in text for text in all_row_texts))
        self.assertFalse(any("VAT (10%" in text for text in all_row_texts))
        self.assertFalse(any("Grand Total" in text for text in all_row_texts))

        # 3. P3 Words check (based on base procurement value)
        p3_text = doc.paragraphs[3].text
        self.assertIn("Two Lakh Four Thousand Nine Hundred Three Taka Only", p3_text)
        self.assertIn("Contractors Profit, vat, overhead cost are excluded", p3_text)

        # 4. Images preserved
        images = [rel.target_ref for rel in doc.part.rels.values() if "image" in rel.target_ref]
        self.assertIn("media/image1.emf", images)

    def test_generate_rumi_quotation(self):
        seed_path = Path("D:/Quotation Preparation/data/drafts/general_supply_14_items.json")
        record = load_draft(seed_path)
        summary = calculate_estimate(record.items)

        rumi_out = self.output_dir / "Test_Rumi.docx"
        RumiQuotationGenerator.generate(record, summary, rumi_out)
        self.assertTrue(rumi_out.exists())

        doc = docx.Document(str(rumi_out))
        # 1. P1 Date updated
        self.assertIn("24/09/2026", doc.paragraphs[1].text)

        # 2. Table: 1 Header + 14 items + 1 Total = 16 rows (6 cols)
        t0 = doc.tables[0]
        self.assertEqual(len(t0.rows), 16)
        self.assertEqual(len(t0.columns), 6)

        # Row 1 check
        r1 = [c.text.strip().replace("\n", " ") for c in t0.rows[1].cells]
        self.assertEqual(r1[0], "1")
        self.assertIn("Enamel Paint", r1[1])
        self.assertEqual(r1[2], "36.4")
        self.assertEqual(r1[3], "Litre")
        self.assertEqual(r1[4], "540")
        self.assertEqual(r1[5], "19,656/-")

        # Total row check: MUST equal Base Value only (2,04,903/-)
        last_row = [c.text.strip().replace("\n", " ") for c in t0.rows[-1].cells]
        self.assertEqual(last_row[0], "Total")
        self.assertEqual(last_row[5], "2,04,903/-")

        # Ensure NO estimate overhead/VAT rows exist
        all_row_texts = [cell.text for row in t0.rows for cell in row.cells]
        self.assertFalse(any("Contractor's profit" in text for text in all_row_texts))
        self.assertFalse(any("VAT (10%" in text for text in all_row_texts))
        self.assertFalse(any("Grand Total" in text for text in all_row_texts))

        # 3. P10 Words check
        p10_text = doc.paragraphs[10].text
        self.assertIn("Two Lakh Four Thousand Nine Hundred Three Taka Only", p10_text)

        # 4. Images preserved
        images = [rel.target_ref for rel in doc.part.rels.values() if "image" in rel.target_ref]
        self.assertTrue(any("image" in img for img in images))

    def test_dynamic_row_count_expansion_and_contraction(self):
        # Test with 3 items (contraction)
        items3 = [
            ProcurementItem(serial_no=1, description="Item A", quantity=Decimal("10"), unit="Nos", base_rate=Decimal("100")),
            ProcurementItem(serial_no=2, description="Item B", quantity=Decimal("20"), unit="Nos", base_rate=Decimal("200")),
            ProcurementItem(serial_no=3, description="Item C", quantity=Decimal("30"), unit="Nos", base_rate=Decimal("300")),
        ]
        rec3 = ProcurementRecord(
            date="2026-09-24",
            title="Three Item Procurement",
            procurement_type="Stores",
            procurement_subtype="General",
            items=items3,
        )
        docs3 = generate_general_supply_documents(rec3, self.output_dir / "run3")
        doc_est3 = docx.Document(str(docs3["estimate"]))
        # 1 header + 3 items + 4 summary = 8 rows
        self.assertEqual(len(doc_est3.tables[0].rows), 8)

        doc_mad3 = docx.Document(str(docs3["madina_quotation"]))
        # 1 header + 3 items + 1 total = 5 rows
        self.assertEqual(len(doc_mad3.tables[0].rows), 5)

        doc_rum3 = docx.Document(str(docs3["rumi_quotation"]))
        # 1 header + 3 items + 1 total = 5 rows
        self.assertEqual(len(doc_rum3.tables[0].rows), 5)

        # Test with 20 items (expansion)
        items20 = [
            ProcurementItem(serial_no=i, description=f"Item {i}", quantity=Decimal("5"), unit="Nos", base_rate=Decimal("50"))
            for i in range(1, 21)
        ]
        rec20 = ProcurementRecord(
            date="2026-09-24",
            title="Twenty Item Procurement",
            procurement_type="Stores",
            procurement_subtype="General",
            items=items20,
        )
        docs20 = generate_general_supply_documents(rec20, self.output_dir / "run20")
        doc_est20 = docx.Document(str(docs20["estimate"]))
        # 1 header + 20 items + 4 summary = 25 rows
        self.assertEqual(len(doc_est20.tables[0].rows), 25)

        doc_mad20 = docx.Document(str(docs20["madina_quotation"]))
        self.assertEqual(len(doc_mad20.tables[0].rows), 22)

        doc_rum20 = docx.Document(str(docs20["rumi_quotation"]))
        self.assertEqual(len(doc_rum20.tables[0].rows), 22)


if __name__ == "__main__":
    unittest.main()
