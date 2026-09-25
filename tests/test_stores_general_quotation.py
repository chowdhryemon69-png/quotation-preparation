"""
Comprehensive Test Suite for Stores General Quotation Generation and Pricing Engine.
"""

import json
import shutil
import hashlib
from pathlib import Path
from decimal import Decimal
import unittest

import docx

from src.core.models import ProcurementItem, ProcurementRecord
from src.core.pricing_engine import (
    calculate_quotation_item_rates,
    generate_quotation_items_for_variant,
    calculate_all_quotation_rates,
)
from src.generators.stores_general_quotation_generator import (
    StoresGeneralQuotationGenerator,
    extract_procurement_scope,
    format_bdt_amount,
    COL_WIDTHS_DXA,
    COL_HEADERS,
)


class TestPricingEngine(unittest.TestCase):
    """Verify deterministic pricing and strict rate inequality."""

    def test_rate_strict_inequality_integers(self):
        """Test Rate 1 == Estimate, Q1 < Q2 < Q3 holds for all integer values."""
        test_rates = [1, 2, 5, 10, 20, 25, 26, 72, 100, 540, 1300, 25000, 100000]
        for r in test_rates:
            dec_r = Decimal(str(r))
            r1, r2, r3 = calculate_quotation_item_rates(dec_r)
            self.assertEqual(r1, dec_r, f"Expected Q1 == Estimate for {r}, got {r1}")
            self.assertGreater(r2, dec_r, f"Expected Q2 > Estimate for {r}, got {r2}")
            self.assertGreater(r3, dec_r, f"Expected Q3 > Estimate for {r}, got {r3}")
            self.assertLess(r1, r2, f"Failed r1 < r2 for {r}: r1={r1}, r2={r2}")
            self.assertLess(r2, r3, f"Failed r2 < r3 for {r}: r2={r2}, r3={r3}")

    def test_rate_strict_inequality_fractional(self):
        """Test Rate 1 == Estimate, Q1 < Q2 < Q3 holds for decimal values."""
        test_rates = [Decimal("0.50"), Decimal("1.25"), Decimal("10.75"), Decimal("99.99")]
        for r in test_rates:
            r1, r2, r3 = calculate_quotation_item_rates(r)
            self.assertEqual(r1, r, f"Expected Q1 == Estimate for {r}, got {r1}")
            self.assertGreater(r2, r, f"Expected Q2 > Estimate for {r}, got {r2}")
            self.assertGreater(r3, r, f"Expected Q3 > Estimate for {r}, got {r3}")
            self.assertLess(r1, r2)
            self.assertLess(r2, r3)


    def test_zero_rate(self):
        """Zero rate returns zero for all variants."""
        r1, r2, r3 = calculate_quotation_item_rates(Decimal("0"))
        self.assertEqual(r1, Decimal("0"))
        self.assertEqual(r2, Decimal("0"))
        self.assertEqual(r3, Decimal("0"))

    def test_pricing_determinism(self):
        """Same input returns identical rates on repeated executions."""
        base = Decimal("540")
        res1 = calculate_quotation_item_rates(base)
        res2 = calculate_quotation_item_rates(base)
        self.assertEqual(res1, res2)

    def test_generate_quotation_items_for_variant(self):
        """Verify QuotationItem objects contain correct variant rates and Q1 equals Estimate."""
        items = [
            ProcurementItem(serial_no=1, description="Item A", quantity=Decimal("2"), unit="pcs", base_rate=Decimal("100")),
            ProcurementItem(serial_no=2, description="Item B", quantity=Decimal("5"), unit="kg", base_rate=Decimal("200")),
        ]
        q1_items = generate_quotation_items_for_variant(items, 1)
        q2_items = generate_quotation_items_for_variant(items, 2)
        q3_items = generate_quotation_items_for_variant(items, 3)

        self.assertEqual(len(q1_items), 2)
        self.assertEqual(q1_items[0].supplier_rate, Decimal("100"))
        self.assertEqual(q1_items[1].supplier_rate, Decimal("200"))
        self.assertLess(q1_items[0].supplier_rate, q2_items[0].supplier_rate)
        self.assertLess(q2_items[0].supplier_rate, q3_items[0].supplier_rate)



class TestStoresGeneralQuotationGenerator(unittest.TestCase):
    """Verify Quotation 1, 2, 3 document generation using reference pads."""

    @classmethod
    def setUpClass(cls):
        cls.pad_dir = Path("D:/Quotation Preparation/samples/quotation/stores/general")
        cls.q1_pad = cls.pad_dir / "Q-1.docx"
        cls.q2_pad = cls.pad_dir / "Q-2.docx"
        cls.q3_pad = cls.pad_dir / "Q-3.docx"

        # Record initial MD5 checksums of master reference files
        cls.initial_hashes = {
            cls.q1_pad: hashlib.md5(cls.q1_pad.read_bytes()).hexdigest(),
            cls.q2_pad: hashlib.md5(cls.q2_pad.read_bytes()).hexdigest(),
            cls.q3_pad: hashlib.md5(cls.q3_pad.read_bytes()).hexdigest(),
        }

    def setUp(self):
        self.test_output = Path("D:/Quotation Preparation/output/test_quotations_milestone")
        self.test_output.mkdir(parents=True, exist_ok=True)

        seed_path = Path("D:/Quotation Preparation/data/drafts/general_supply_14_items.json")
        seed = json.loads(seed_path.read_text(encoding="utf-8"))
        self.items = [
            ProcurementItem(
                serial_no=it["serial_no"],
                description=it["description"],
                specification=it.get("specification", ""),
                quantity=Decimal(str(it["quantity"])),
                unit=it["unit"],
                base_rate=Decimal(str(it.get("unit_rate") or it.get("base_rate"))),
            )
            for it in seed["items"]
        ]
        self.record = ProcurementRecord(
            date=seed["date"],
            title=seed["title"],
            procurement_type="Stores",
            procurement_subtype="General",
            items=self.items,
        )

    def tearDown(self):
        if self.test_output.exists():
            shutil.rmtree(self.test_output)

        # Assert master pads remain 100% unaltered
        for pad, initial_hash in self.initial_hashes.items():
            current_hash = hashlib.md5(pad.read_bytes()).hexdigest()
            self.assertEqual(
                current_hash,
                initial_hash,
                f"Master reference pad {pad.name} was modified!",
            )

    def test_extract_procurement_scope(self):
        """Test scope extraction from various title formats."""
        t1 = 'Official Cost Estimate for "Procurement of Paints, Thinner, etc. for MMD1."'
        self.assertEqual(
            extract_procurement_scope(t1),
            "Procurement of Paints, Thinner, etc. for MMD1.",
        )
        t2 = 'Subject: Procurement of Hardware Items'
        self.assertEqual(extract_procurement_scope(t2), "Procurement of Hardware Items")

    def test_template_resolution(self):
        """Verify generator correctly locates Q-1.docx, Q-2.docx, Q-3.docx."""
        p1 = StoresGeneralQuotationGenerator.resolve_template(1)
        p2 = StoresGeneralQuotationGenerator.resolve_template(2)
        p3 = StoresGeneralQuotationGenerator.resolve_template(3)
        self.assertTrue(p1.exists())
        self.assertTrue(p2.exists())
        self.assertTrue(p3.exists())
        self.assertEqual(p1.name, "Q-1.docx")
        self.assertEqual(p2.name, "Q-2.docx")
        self.assertEqual(p3.name, "Q-3.docx")

    def test_generate_all_quotations(self):
        """Generate all three quotations and verify file existence and rates."""
        docs = StoresGeneralQuotationGenerator.generate_all(self.record, self.test_output)
        self.assertIn("quotation_1", docs)
        self.assertIn("quotation_2", docs)
        self.assertIn("quotation_3", docs)

        q1_file = docs["quotation_1"]
        q2_file = docs["quotation_2"]
        q3_file = docs["quotation_3"]

        self.assertTrue(q1_file.exists())
        self.assertTrue(q2_file.exists())
        self.assertTrue(q3_file.exists())

        # Assert no duplicate files
        all_files = list(self.test_output.glob("*.docx"))
        self.assertEqual(len(all_files), 3)

        # Inspect generated documents
        doc1 = docx.Document(str(q1_file))
        doc2 = docx.Document(str(q2_file))
        doc3 = docx.Document(str(q3_file))

        # Check table counts
        self.assertEqual(len(doc1.tables), 1)
        self.assertEqual(len(doc2.tables), 1)
        self.assertEqual(len(doc3.tables), 1)

        t1 = doc1.tables[0]
        t2 = doc2.tables[0]
        t3 = doc3.tables[0]

        # Check row count: 1 header + 14 items + 1 Total = 16 rows (old 44-row placeholder table is gone)
        self.assertEqual(len(t1.rows), 16)
        self.assertEqual(len(t2.rows), 16)
        self.assertEqual(len(t3.rows), 16)

        # Check 7 headers
        expected_headers = ["Sl. No.", "Description of Item", "Technical Specification", "Qty", "Unit", "Rate (BDT)", "Cost (BDT)"]
        for c_idx, h in enumerate(expected_headers):
            self.assertEqual(t1.rows[0].cells[c_idx].text.strip(), h)
            self.assertEqual(t2.rows[0].cells[c_idx].text.strip(), h)
            self.assertEqual(t3.rows[0].cells[c_idx].text.strip(), h)

        # Check rate inequality, distinction from Estimate, and Cost = Qty * Rate for all 14 items
        q1_costs, q2_costs, q3_costs = [], [], []
        for r_idx in range(1, 15):
            item = self.items[r_idx - 1]
            est_raw = int(item.base_rate)
            r1_raw = int(t1.rows[r_idx].cells[5].text.strip().replace(",", ""))
            r2_raw = int(t2.rows[r_idx].cells[5].text.strip().replace(",", ""))
            r3_raw = int(t3.rows[r_idx].cells[5].text.strip().replace(",", ""))

            c1_raw = int(t1.rows[r_idx].cells[6].text.strip().replace(",", ""))
            c2_raw = int(t2.rows[r_idx].cells[6].text.strip().replace(",", ""))
            c3_raw = int(t3.rows[r_idx].cells[6].text.strip().replace(",", ""))

            q1_costs.append(c1_raw)
            q2_costs.append(c2_raw)
            q3_costs.append(c3_raw)

            # Verify Cost = Qty * Rate
            expected_c1 = int(round(item.quantity * r1_raw))
            expected_c2 = int(round(item.quantity * r2_raw))
            expected_c3 = int(round(item.quantity * r3_raw))
            self.assertEqual(c1_raw, expected_c1, f"Row {r_idx}: Q1 Cost mismatch")
            self.assertEqual(c2_raw, expected_c2, f"Row {r_idx}: Q2 Cost mismatch")
            self.assertEqual(c3_raw, expected_c3, f"Row {r_idx}: Q3 Cost mismatch")

            # Requirement: Q1 == Estimate rate, Q2 > Estimate rate, Q3 > Estimate rate
            self.assertEqual(
                r1_raw,
                est_raw,
                f"Row {r_idx}: Rate 1 ({r1_raw}) must equal Estimate rate ({est_raw})",
            )
            self.assertGreater(
                r2_raw,
                est_raw,
                f"Row {r_idx}: Rate 2 ({r2_raw}) must be greater than Estimate rate ({est_raw})",
            )
            self.assertGreater(
                r3_raw,
                est_raw,
                f"Row {r_idx}: Rate 3 ({r3_raw}) must be greater than Estimate rate ({est_raw})",
            )

            # Requirement: Q1 < Q2 < Q3
            self.assertLess(
                r1_raw,
                r2_raw,
                f"Row {r_idx}: Rate 1 ({r1_raw}) not less than Rate 2 ({r2_raw})",
            )
            self.assertLess(
                r2_raw,
                r3_raw,
                f"Row {r_idx}: Rate 2 ({r2_raw}) not less than Rate 3 ({r3_raw})",
            )

        # Check Total Row (Row 15)
        for doc_tbl, expected_sum in [(t1, sum(q1_costs)), (t2, sum(q2_costs)), (t3, sum(q3_costs))]:
            tot_row = doc_tbl.rows[15]
            self.assertIn("Total", tot_row.cells[0].text)
            sum_cell_val = int(tot_row.cells[6].text.strip().replace(",", ""))
            self.assertEqual(sum_cell_val, expected_sum)

        # Check Dynamic Date replacement in each document (matches 24.09.2026 from 2026-09-24)
        for d in (doc1, doc2, doc3):
            date_found = any("24.09.2026" in p.text for p in d.paragraphs)
            self.assertTrue(date_found, "Dynamic quotation date 24.09.2026 not found in document paragraphs")

        # Check Subject line in each document
        s1 = [p.text for p in doc1.paragraphs if "quotation for" in p.text.lower()]
        s2 = [p.text for p in doc2.paragraphs if "quotation for" in p.text.lower()]
        s3 = [p.text for p in doc3.paragraphs if "quotation for" in p.text.lower()]
        self.assertEqual(len(s1), 1)
        self.assertEqual(len(s2), 1)
        self.assertEqual(len(s3), 1)
        self.assertIn("Paints, Thinner, Red Oxide Primer", s1[0])
        self.assertIn("Paints, Thinner, Red Oxide Primer", s2[0])
        self.assertIn("Paints, Thinner, Red Oxide Primer", s3[0])



if __name__ == "__main__":
    unittest.main()
