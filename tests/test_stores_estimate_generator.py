"""
Unit tests for Stores Estimate Document Generation.
Master Reference: samples/estimate/stores/estimate.docx

Verifies:
1. Valid procurement record generates Stores Estimate DOCX.
2. Master reference sample remains 100% untouched (verified via MD5).
3. Page layout is preserved: Legal size (8.5 x 14.0 inches), 1.0 in margins.
4. Correct number of table rows generated for various item counts (14, 5, 1).
5. Item columns correctly formatted (SL, Name, Specification, Unit, Qty, Rate, Cost).
6. Summary rows contain correct calculated values:
   - Total (Base Value)
   - Contractor's profit (10%) + Overhead (2%) + AIT (5%)
   - VAT (10% on Grand Total)
   - Grand Total
7. Amount in words (English) accurately reflects Grand Total.
8. Committee and Approval tables are 100% preserved.
9. Error handling when template file is missing.
"""

import hashlib
import tempfile
import unittest
from pathlib import Path
from decimal import Decimal
import docx

from src.core.models import ProcurementItem, ProcurementRecord, EstimatePersonnel
from src.core.calculator import calculate_estimate
from src.core.draft_storage import load_draft
from src.generators.stores_estimate_generator import (
    StoresEstimateGenerator,
    DEFAULT_STORES_ESTIMATE_TEMPLATE,
    format_bdt_amount,
)


def get_file_md5(path: Path) -> str:
    hasher = hashlib.md5()
    with open(path, "rb") as f:
        hasher.update(f.read())
    return hasher.hexdigest()


class TestStoresEstimateGenerator(unittest.TestCase):
    """Test suite for StoresEstimateGenerator."""

    @classmethod
    def setUpClass(cls):
        # Record MD5 hash of master reference file to guarantee zero modification
        cls.est_md5 = get_file_md5(DEFAULT_STORES_ESTIMATE_TEMPLATE)

    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.output_dir = Path(self.temp_dir.name)

    def tearDown(self):
        self.temp_dir.cleanup()

    @classmethod
    def tearDownClass(cls):
        # Guarantee master reference sample was never modified
        assert get_file_md5(DEFAULT_STORES_ESTIMATE_TEMPLATE) == cls.est_md5, (
            "Master Stores estimate reference file was altered!"
        )

    def test_bdt_formatting(self):
        """Verify Bangladeshi comma notation."""
        self.assertEqual(format_bdt_amount(Decimal("50000")), "50,000")
        self.assertEqual(format_bdt_amount(Decimal("178002")), "1,78,002")
        self.assertEqual(format_bdt_amount(Decimal("30260")), "30,260")
        self.assertEqual(format_bdt_amount(Decimal("231402")), "2,31,402")

    def test_generate_stores_estimate_14_items(self):
        """Verify Stores Estimate generation with 14 items from draft."""
        seed_path = Path("D:/Quotation Preparation/data/drafts/general_supply_14_items.json")
        record = load_draft(seed_path)
        summary = calculate_estimate(record.items)

        est_out = self.output_dir / "Test_Stores_Estimate.docx"
        StoresEstimateGenerator.generate(record, summary, est_out)
        self.assertTrue(est_out.exists())

        doc = docx.Document(str(est_out))

        # 1. Page setup: Legal portrait (8.5 x 14 in), 1 in margins
        sec = doc.sections[0]
        self.assertAlmostEqual(sec.page_width.inches, 8.5, places=1)
        self.assertAlmostEqual(sec.page_height.inches, 14.0, places=1)
        self.assertAlmostEqual(sec.top_margin.inches, 1.0, places=1)
        self.assertAlmostEqual(sec.bottom_margin.inches, 1.0, places=1)
        self.assertAlmostEqual(sec.left_margin.inches, 1.0, places=1)
        self.assertAlmostEqual(sec.right_margin.inches, 1.0, places=1)

        # 2. Subject Paragraph (P0)
        self.assertIn("Official Cost Estimate", doc.paragraphs[0].text)

        # 3. Table 0: 1 Header + 14 items + 4 summary = 19 rows
        t0 = doc.tables[0]
        self.assertEqual(len(t0.rows), 19)

        # 4. Item 1
        r1_cells = [c.text.strip().replace("\n", " ") for c in t0.rows[1].cells]
        self.assertEqual(r1_cells[0], "1")
        self.assertEqual(r1_cells[1], "Enamel Paint")
        self.assertIn("Color: White", r1_cells[2])
        self.assertEqual(r1_cells[3], "Litre")
        self.assertEqual(r1_cells[4], "36.4")
        self.assertEqual(r1_cells[5], "540")
        self.assertEqual(r1_cells[6], "19,656")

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

        # 6. Amount in words (English)
        words_p = [p.text for p in doc.paragraphs if "in words:" in p.text.lower()]
        self.assertTrue(len(words_p) > 0)
        self.assertIn("Two Lakh Sixty-Six Thousand Three Hundred Seventy-Four Taka Only", words_p[0])

        # 7. Preserved Committee and Approval tables
        self.assertEqual(len(doc.tables), 3)
        self.assertEqual(len(doc.tables[1].rows), 2)
        self.assertEqual(len(doc.tables[2].rows), 1)

    def test_generate_stores_estimate_dynamic_row_count(self):
        """Verify dynamic table contraction to 2 items and expansion to 20 items."""
        # 2 items
        items_2 = [
            ProcurementItem(
                serial_no=1,
                description="Item A",
                specification="Spec A",
                quantity=Decimal("5"),
                unit="Nos",
                base_rate=Decimal("1000"),
            ),
            ProcurementItem(
                serial_no=2,
                description="Item B",
                specification="Spec B",
                quantity=Decimal("2"),
                unit="Set",
                base_rate=Decimal("2500"),
            ),
        ]
        rec_2 = ProcurementRecord(
            date="2026-09-25",
            title="Procurement of Items A and B",
            procurement_type="Stores",
            procurement_subtype="General",
            items=items_2,
        )
        summary_2 = calculate_estimate(items_2)
        out_2 = self.output_dir / "Est_2_items.docx"
        StoresEstimateGenerator.generate(rec_2, summary_2, out_2)

        doc_2 = docx.Document(str(out_2))
        # 1 header + 2 items + 4 summary = 7 rows
        self.assertEqual(len(doc_2.tables[0].rows), 7)
        self.assertEqual(doc_2.tables[0].rows[1].cells[1].text.strip(), "Item A")
        self.assertEqual(doc_2.tables[0].rows[2].cells[1].text.strip(), "Item B")
        self.assertEqual(doc_2.tables[0].rows[3].cells[0].text.strip(), "Total")

        # 20 items
        items_20 = [
            ProcurementItem(
                serial_no=i,
                description=f"Product {i}",
                specification=f"Spec {i}",
                quantity=Decimal("1"),
                unit="Pcs",
                base_rate=Decimal("100"),
            )
            for i in range(1, 21)
        ]
        rec_20 = ProcurementRecord(
            date="2026-09-25",
            title="Procurement of 20 Products",
            procurement_type="Stores",
            procurement_subtype="General",
            items=items_20,
        )
        summary_20 = calculate_estimate(items_20)
        out_20 = self.output_dir / "Est_20_items.docx"
        StoresEstimateGenerator.generate(rec_20, summary_20, out_20)

        doc_20 = docx.Document(str(out_20))
        # 1 header + 20 items + 4 summary = 25 rows
        self.assertEqual(len(doc_20.tables[0].rows), 25)
        self.assertEqual(doc_20.tables[0].rows[20].cells[1].text.strip(), "Product 20")
        self.assertEqual(doc_20.tables[0].rows[21].cells[0].text.strip(), "Total")

    def test_missing_template_error_message(self):
        """Verify helpful FileNotFoundError when template cannot be found."""
        fake_path = self.output_dir / "non_existent_dir" / "missing.docx"
        items = [
            ProcurementItem(
                serial_no=1,
                description="Test Item",
                specification="",
                quantity=Decimal("1"),
                unit="Nos",
                base_rate=Decimal("500"),
            )
        ]
        rec = ProcurementRecord(
            date="2026-09-25",
            title="Test Title",
            procurement_type="Stores",
            procurement_subtype="General",
            items=items,
        )
        summary = calculate_estimate(items)

        with self.assertRaises(FileNotFoundError) as ctx:
            StoresEstimateGenerator.generate(rec, summary, self.output_dir / "out.docx", template_path=fake_path)
        self.assertIn("not found", str(ctx.exception))

    def test_generate_stores_estimate_with_custom_personnel(self):
        """Verify custom personnel selection updates names and IDs while preserving all static wording."""
        from src.core.models import EstimatePersonnel, PersonnelMember

        pers = EstimatePersonnel(
            member_secretary=PersonnelMember(name_en="Engr. Custom Sec", employee_id="1-99001"),
            member_1=PersonnelMember(name_en="Engr. Custom M1", employee_id="1-99002"),
            member_2=PersonnelMember(name_en="Engr. Custom M2", employee_id="1-99003"),
            chairperson=PersonnelMember(name_en="Engr. Custom Chair", employee_id="1-99004"),
            proposed_by=PersonnelMember(name_en="Engr. Custom Sec", employee_id="1-99001"),
            certified_by=PersonnelMember(name_en="Engr. Custom Chair", employee_id="1-99004"),
            approved_by=PersonnelMember(name_en="Engr. Custom Approver", employee_id="01-99005"),
        )
        items = [
            ProcurementItem(
                serial_no=1,
                description="Test Item",
                specification="Spec A",
                quantity=Decimal("10"),
                unit="Nos",
                base_rate=Decimal("150"),
            )
        ]
        rec = ProcurementRecord(
            date="2026-09-25",
            title="Procurement with Custom Personnel",
            procurement_type="Stores",
            procurement_subtype="General",
            items=items,
            estimate_personnel=pers,
        )
        summary = calculate_estimate(items)
        out_file = self.output_dir / "Custom_Personnel_Estimate.docx"
        StoresEstimateGenerator.generate(rec, summary, out_file)
        self.assertTrue(out_file.exists())

        doc = docx.Document(str(out_file))

        # Table 1: Committee
        t1 = doc.tables[1]
        self.assertEqual(t1.rows[0].cells[0].text.strip(), "Specification and Estimate Committee")

        # Member Secretary (Col 0)
        c0_text = t1.rows[1].cells[0].text
        self.assertIn("(Engr. Custom Sec)", c0_text)
        self.assertIn("BPDB ID: 1-99001", c0_text)
        self.assertIn("& Member Secretary", c0_text)
        self.assertIn("Standing Committee for Determining Rates", c0_text)

        # Member 1 (Col 1)
        c1_text = t1.rows[1].cells[1].text
        self.assertIn("(Engr. Custom M1)", c1_text)
        self.assertIn("BPDB ID: 1-99002", c1_text)
        self.assertIn("& Member", c1_text)

        # Member 2 (Col 2)
        c2_text = t1.rows[1].cells[2].text
        self.assertIn("(Engr. Custom M2)", c2_text)
        self.assertIn("BPDB ID: 1-99003", c2_text)
        self.assertIn("& Member", c2_text)

        # Chairperson (Col 3)
        c3_text = t1.rows[1].cells[3].text
        self.assertIn("(Engr. Custom Chair)", c3_text)
        self.assertIn("BPDB ID: 1-99004", c3_text)
        self.assertIn("& Chairperson", c3_text)

        # Table 2: Approval
        t2 = doc.tables[2]
        # Proposed by (Col 0)
        t2_c0 = t2.rows[0].cells[0].text
        self.assertIn("Proposed and Processed by", t2_c0)
        self.assertIn("(Engr. Custom Sec)", t2_c0)
        self.assertIn("BPDB ID: 1-99001", t2_c0)

        # Certified by (Col 1)
        t2_c1 = t2.rows[0].cells[1].text
        self.assertIn("Certified by", t2_c1)
        self.assertIn("(Engr. Custom Chair)", t2_c1)
        self.assertIn("BPDB ID: 1-99004", t2_c1)

        # Approved by (Col 2)
        t2_c2 = t2.rows[0].cells[2].text
        self.assertIn("Approved by", t2_c2)
        self.assertIn("(Engr. Custom Approver)", t2_c2)
        self.assertIn("BPDB ID: 01-99005", t2_c2)

    def test_estimate_personnel_from_committee_member_sample(self):
        """
        Verify that selecting members from samples/estimate/committee member.docx
        accurately updates their name, BPDB ID, and designation, while preserving
        all committee roles (& Member, & Member Secretary, & Chairperson) and approval labels.
        """
        from src.core.personnel_manager import get_personnel_by_name

        pers = EstimatePersonnel(
            member_secretary=get_personnel_by_name("Md. Arkiarem Chowdhury Emon"),
            member_1=get_personnel_by_name("Abhijit Chandra Paul"),
            member_2=get_personnel_by_name("Gazi Md. Enayet Ullah"),
            chairperson=get_personnel_by_name("Md. Koysul Bari"),
            proposed_by=get_personnel_by_name("Md. Arkiarem Chowdhury Emon"),
            certified_by=get_personnel_by_name("Md. Koysul Bari"),
            approved_by=get_personnel_by_name("Mahmud Hasan"),
        )
        items = [
            ProcurementItem(
                serial_no=1,
                description="Test Item",
                specification="Spec A",
                quantity=Decimal("5"),
                unit="Nos",
                base_rate=Decimal("100"),
            )
        ]
        rec = ProcurementRecord(
            date="2026-09-28",
            title="Procurement with Official Committee Members",
            procurement_type="Stores",
            procurement_subtype="General",
            items=items,
            estimate_personnel=pers,
        )
        summary = calculate_estimate(items)
        out_file = self.output_dir / "Official_Committee_Estimate.docx"
        StoresEstimateGenerator.generate(rec, summary, out_file)
        self.assertTrue(out_file.exists())

        doc = docx.Document(str(out_file))

        # Table 1: Committee
        t1 = doc.tables[1]
        # Col 0: Member Secretary (Md. Arkiarem Chowdhury Emon)
        c0_text = t1.rows[1].cells[0].text
        self.assertIn("(Md. Arkiarem Chowdhury Emon)", c0_text)
        self.assertIn("BPDB ID: 1-02704", c0_text)
        self.assertIn("Assistant Engineer\n   MMD-1", c0_text)
        self.assertIn("& Member Secretary", c0_text)

        # Col 1: Member 1 (Abhijit Chandra Paul - Sub-Divisional Engineer)
        c1_text = t1.rows[1].cells[1].text
        self.assertIn("(Abhijit Chandra Paul)", c1_text)
        self.assertIn("BPDB ID: 01-02283", c1_text)
        self.assertIn("Sub-Divisional Engineer\n   EMD-2", c1_text)
        self.assertIn("& Member", c1_text)

        # Col 2: Member 2 (Gazi Md. Enayet Ullah - Assistant Director)
        c2_text = t1.rows[1].cells[2].text
        self.assertIn("(Gazi Md. Enayet Ullah)", c2_text)
        self.assertIn("BPDB ID: 33-0331", c2_text)
        self.assertIn("Assistant Director\nRegional Accounts Office", c2_text)
        self.assertIn("& Member", c2_text)

        # Col 3: Chairperson (Md. Koysul Bari)
        c3_text = t1.rows[1].cells[3].text
        self.assertIn("(Md. Koysul Bari)", c3_text)
        self.assertIn("BPDB ID: 1-01948", c3_text)
        self.assertIn("Executive Engineer\nMMD-1", c3_text)
        self.assertIn("& Chairperson", c3_text)

        # Table 2: Approval
        t2 = doc.tables[2]
        self.assertIn("Proposed and Processed by", t2.rows[0].cells[0].text)
        self.assertIn("Certified by", t2.rows[0].cells[1].text)
        self.assertIn("Approved by", t2.rows[0].cells[2].text)


if __name__ == "__main__":
    unittest.main()

