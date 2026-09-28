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
        import zipfile
        import xml.etree.ElementTree as ET

        out_file = self.test_dir / "Bazar_Committee_Order.docx"
        res = BazarCommitteeOrderGenerator.generate(self.record, out_file)
        self.assertEqual(res, out_file)
        self.assertTrue(out_file.exists())

        # Verify docx packaging integrity
        with zipfile.ZipFile(out_file) as zf:
            self.assertIsNone(zf.testzip())
            xml_content = zf.read("word/document.xml")
            ET.fromstring(xml_content)

        doc = docx.Document(str(out_file))
        # Inspect main order paragraph (P12)
        p12_text = doc.paragraphs[12].text
        self.assertIn("Procurement of Paints, Thinner, etc. for MMD1.", p12_text)
        # Ensure concluding sentence was NOT truncated
        self.assertTrue(
            p12_text.endswith("চট্টগ্রামের উদ্দেশে কর্মস্থল ত্যাগ করবেন এবং বাজার দর তালিকা পেশ করবেন।"),
            f"P12 truncated! Ending: {p12_text[-50:]}",
        )
        # Verify date memo lines P8 and P15
        self.assertIn("২৪/০৯/২০২৬ ইং", doc.paragraphs[8].text)
        self.assertIn("২৪/০৯/২০২৬ ইং", doc.paragraphs[15].text)

    def test_generate_rm_order(self):
        """Generate R&M Bazar Committee Order and inspect output."""
        import zipfile
        import xml.etree.ElementTree as ET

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

        # Verify docx packaging integrity
        with zipfile.ZipFile(out_file) as zf:
            self.assertIsNone(zf.testzip())
            xml_content = zf.read("word/document.xml")
            ET.fromstring(xml_content)

        doc = docx.Document(str(out_file))
        p11_text = doc.paragraphs[11].text
        self.assertIn("Repair and Maintenance of Vehicle No 123", p11_text)
        # Ensure concluding sentence was NOT truncated
        self.assertTrue(
            p11_text.endswith("চট্টগ্রামের উদ্দেশে কর্মস্থল ত্যাগ করিবেন এবং বাজার দর তালিকা পেশ করিবেন।"),
            f"P11 truncated! Ending: {p11_text[-50:]}",
        )
        # Verify no stray conjunction remnants from the original template
        self.assertNotIn(" ও ", p11_text[:120])
        # Verify date memo lines P8 and P14
        self.assertIn("২৪/০৯/২০২৬ ইং", doc.paragraphs[8].text)
        self.assertIn("২৪/০৯/২০২৬ ইং", doc.paragraphs[14].text)

    def test_bazar_committee_personnel_custom_members(self):
        """Verify Table 0 and bottom distribution list dynamically update with custom members."""
        from src.core.personnel_manager import get_personnel_by_name, get_bazar_personnel_names_bn

        # Verify Bangla names list has exactly the 8 members from reference
        bn_names = get_bazar_personnel_names_bn()
        self.assertEqual(len(bn_names), 8)
        self.assertIn("জনাব মোঃ কায়সুল বারী", bn_names)
        self.assertIn("জনাব তারেক আহমেদ", bn_names)
        self.assertIn("জনাব অভিজিৎ চন্দ্র পাল", bn_names)
        self.assertIn("জনাব গাজী মোঃ এনায়েত উল্লাহ", bn_names)

        # Build custom personnel using Bangla or English lookups
        custom_pers = BazarCommitteePersonnel(
            president=get_personnel_by_name("জনাব মোঃ কায়সুল বারী"),
            member_1=get_personnel_by_name("জনাব তারেক আহমেদ"),
            member_2=get_personnel_by_name("জনাব অভিজিৎ চন্দ্র পাল"),
            member_secretary=get_personnel_by_name("জনাব গাজী মোঃ এনায়েত উল্লাহ"),
        )
        self.record.bazar_committee_personnel = custom_pers

        out_file = self.test_dir / "Bazar_Committee_Order.docx"
        BazarCommitteeOrderGenerator.generate(self.record, out_file)

        doc = docx.Document(str(out_file))

        # 1. Verify Table 0 Members
        t0 = doc.tables[0]
        # Row 1: Convener (Koysul Bari)
        self.assertIn("Rbve ‡gvt Kqmyj evix", t0.rows[1].cells[1].text)
        # Row 2: Member 1 (Tareque Ahmed)
        self.assertIn("জনাব তারেক আহমেদ", t0.rows[2].cells[1].text)
        self.assertIn("সহকারী প্রকৌশলী, যাসবি-২", t0.rows[2].cells[1].text)
        # Row 3: Member 2 (Abhijit Chandra Paul)
        self.assertIn("জনাব অভিজিৎ চন্দ্র পাল", t0.rows[3].cells[1].text)
        self.assertIn("উপ-বিভাগীয় প্রকৌশলী, বৈসবি-২", t0.rows[3].cells[1].text)
        # Row 4: Member Sec (Gazi Md. Enayet Ullah)
        self.assertIn("জনাব গাজী মোঃ এনায়েত উল্লাহ", t0.rows[4].cells[1].text)
        self.assertIn("সহকারী পরিচালক (হিসাব)", t0.rows[4].cells[1].text)

        # 2. Verify Bottom Section (Distribution list)
        found_m1 = False
        found_m2 = False
        found_sec = False
        for p in doc.paragraphs:
            txt = p.text
            if ("2|" in txt or "২|" in txt) and "তারেক আহমেদ" in txt:
                found_m1 = True
            if ("3|" in txt or "৩|" in txt) and "অভিজিৎ চন্দ্র পাল" in txt:
                found_m2 = True
            if ("4|" in txt or "৪|" in txt) and "গাজী মোঃ এনায়েত উল্লাহ" in txt:
                found_sec = True

        self.assertTrue(found_m1, "Member 1 (Tareque Ahmed) not found in bottom distribution list!")
        self.assertTrue(found_m2, "Member 2 (Abhijit Chandra Paul) not found in bottom distribution list!")
        self.assertTrue(found_sec, "Member Sec (Gazi Md. Enayet Ullah) not found in bottom distribution list!")

    def test_bazar_committee_convener_signature_update(self):
        """Verify Table 1 & Table 2 convener signature blocks update when a non-default convener is chosen."""
        from src.core.personnel_manager import get_personnel_by_name

        alt_convener = get_personnel_by_name("Tareque Ahmed")
        self.record.bazar_committee_personnel = BazarCommitteePersonnel(
            president=alt_convener,
            member_1=get_personnel_by_name("Md. Rezaul Karim"),
            member_2=get_personnel_by_name("Md. Kamrul Hasan"),
            member_secretary=get_personnel_by_name("Md. Arkiarem Chowdhury Emon"),
        )

        out_file = self.test_dir / "Bazar_Committee_Order.docx"
        BazarCommitteeOrderGenerator.generate(self.record, out_file)

        doc = docx.Document(str(out_file))
        # Table 1: should have Tareque Ahmed's Bangla name and ID
        t1_text = doc.tables[1].rows[0].cells[0].text
        self.assertIn("তারেক আহমেদ", t1_text)
        self.assertIn("1-02654", t1_text)

        # Table 2: should have Tareque Ahmed's designation and dept
        t2_text = doc.tables[2].rows[0].cells[0].text
        self.assertIn("সহকারী প্রকৌশলী", t2_text)


if __name__ == "__main__":
    unittest.main()

