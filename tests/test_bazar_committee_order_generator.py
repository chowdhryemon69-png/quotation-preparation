"""
Unit tests for BazarCommitteeOrderGenerator.

Verifies:
1. Template resolution for Stores and R&M.
2. Dynamic scope and date replacement.
3. Master reference sample MD5 hash invariance.
4. Output filename is strictly Bazar_Committee_Order.docx without duplicates.
"""

import hashlib
import shutil
from pathlib import Path
from decimal import Decimal
import unittest

import docx

from src.core.models import ProcurementItem, ProcurementRecord, BazarCommitteePersonnel, PersonnelMember
from src.generators.bazar_committee_order_generator import (
    BazarCommitteeOrderGenerator,
    to_bangla_digits,
    to_bangla_date,
)


class TestBazarCommitteeOrderGenerator(unittest.TestCase):
    """Test suite for BazarCommitteeOrderGenerator."""

    @classmethod
    def setUpClass(cls):
        cls.stores_tmpl = Path("D:/Quotation Preparation/samples/bazar_committee_order/stores/Bazar comity Doptaradesh (2).docx")
        cls.rm_tmpl = Path("D:/Quotation Preparation/samples/bazar_committee_order/r_and_m/Bazar comity Doptaradesh (1).docx")

        cls.initial_hashes = {
            cls.stores_tmpl: hashlib.md5(cls.stores_tmpl.read_bytes()).hexdigest(),
            cls.rm_tmpl: hashlib.md5(cls.rm_tmpl.read_bytes()).hexdigest(),
        }

    def setUp(self):
        self.test_dir = Path("D:/Quotation Preparation/output/test_bazar_gen")
        self.test_dir.mkdir(parents=True, exist_ok=True)

        self.record = ProcurementRecord(
            date="2026-09-24",
            title='Official Cost Estimate for "Procurement of Paints, Thinner, etc. for MMD1."',
            procurement_type="Stores",
            procurement_subtype="General",
            items=[
                ProcurementItem(serial_no=1, description="Paint", quantity=Decimal("10"), unit="Ltr", base_rate=Decimal("500")),
            ],
        )

    def tearDown(self):
        if self.test_dir.exists():
            shutil.rmtree(self.test_dir)

        # Assert reference samples are 100% untouched
        for f, initial_h in self.initial_hashes.items():
            curr_h = hashlib.md5(f.read_bytes()).hexdigest()
            self.assertEqual(curr_h, initial_h, f"Sample file {f.name} was modified!")

    def test_bangla_date_conversion(self):
        """Test conversion of ASCII dates to Bengali numerals."""
        self.assertEqual(to_bangla_digits("1234567890"), "১২৩৪৫৬৭৮৯০")
        self.assertEqual(to_bangla_date("2026-09-24"), "২৪/০৯/২০২৬")
        self.assertEqual(to_bangla_date("24.09.2026"), "২৪/০৯/২০২৬")
        self.assertEqual(to_bangla_date("24/09/2026"), "২৪/০৯/২০২৬")

    def test_template_resolution(self):
        """Verify Stores and R&M template paths resolve accurately."""
        s_tmpl = BazarCommitteeOrderGenerator.resolve_template("Stores")
        rm_tmpl = BazarCommitteeOrderGenerator.resolve_template("R&M")
        self.assertTrue(s_tmpl.exists())
        self.assertTrue(rm_tmpl.exists())
        self.assertEqual(s_tmpl.name, "Bazar comity Doptaradesh (2).docx")
        self.assertEqual(rm_tmpl.name, "Bazar comity Doptaradesh (1).docx")

    def test_generate_stores_order(self):
        """Generate Stores Bazar Committee Order and inspect output."""
        out_file = self.test_dir / "Bazar_Committee_Order.docx"
        res = BazarCommitteeOrderGenerator.generate(self.record, out_file)
        self.assertEqual(res, out_file)
        self.assertTrue(out_file.exists())

        doc = docx.Document(str(out_file))
        # Inspect main order paragraph (P12)
        p12_text = doc.paragraphs[12].text
        self.assertIn("Procurement of Paints, Thinner, etc. for MMD1.", p12_text)
        self.assertIn("২৪/০৯/২০২৬", doc.paragraphs[8].text)

    def test_generate_rm_order(self):
        """Generate R&M Bazar Committee Order and inspect output."""
        rm_record = ProcurementRecord(
            date="2026-09-24",
            title='Repair and Maintenance of Vehicle No 123',
            procurement_type="R&M",
            procurement_subtype="General",
            items=self.record.items,
        )
        out_file = self.test_dir / "Bazar_Committee_Order.docx"
        res = BazarCommitteeOrderGenerator.generate(rm_record, out_file)
        self.assertEqual(res, out_file)
        self.assertTrue(out_file.exists())

        doc = docx.Document(str(out_file))
        p11_text = doc.paragraphs[11].text
        self.assertIn("Repair and Maintenance of Vehicle No 123", p11_text)
        self.assertIn("২৪/০৯/২০২৬", doc.paragraphs[8].text)


if __name__ == "__main__":
    unittest.main()
