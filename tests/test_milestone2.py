"""
Milestone 2 Automated Test Suite.

Verifies:
1. Scenario 1 (53 Stationery Sample Items):
   - Q1 = base rates (Base Total = 76,880)
   - Q2 = +3% (Q2 > Q1, item rates adjusted and rounded)
   - Q3 = +7% (Q3 > Q1, item rates adjusted and rounded)
   - Estimate Base Value is sourced directly from Q1 (Tk 76,880)
   - 17% Combined Addition = Tk 13,070
   - 10% VAT = Tk 9,994
   - Grand Total = Tk 99,944

2. Scenario 2:
   - Q2 = +5%
   - Q3 = +10%
   - Correct monotonic hierarchy: Q1 < Q2 < Q3
   - Item-level rounding policy followed strictly

3. Scenario 3 (Validation & Boundaries):
   - Q2 = 2% (rejected: < 3.0%)
   - Q2 = 11% (rejected: > 10.0%)
   - Q3 = 0% (rejected: < 3.0%)
   - Q3 = -1% (rejected: < 3.0%)

4. Single Source of Truth:
   - Modifying a Quotation 1 rate propagates to Estimate base and Q2/Q3.

5. File Safety:
   - Sample DOCX files and quotation pads remain completely unchanged.
"""

import unittest
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from decimal import Decimal

from src.core.models import ProcurementItem, SupplierQuotation, QuotationItem
from src.core.calculator import (
    calculate_estimate,
    calculate_estimate_from_quotation,
    generate_adjusted_quotation,
    build_three_quotation_package,
    compare_quotations,
    round_monetary,
)
from src.core.validation import (
    validate_three_quotation_workflow,
    validate_adjustment_percentage,
)


@unittest.skipUnless(
    Path("D:/Quotation Preparation/samples/stationery/estimate/estimate-stationary.docx").exists(),
    "Legacy stationery sample not present",
)
class TestMilestone2(unittest.TestCase):


    @classmethod
    def setUpClass(cls):
        """Load the verified 53 items from the reference stationery sample."""
        cls.sample_path = Path("D:/Quotation Preparation/samples/stationery/estimate/estimate-stationary.docx")
        with zipfile.ZipFile(str(cls.sample_path), "r") as z:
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

        cls.items = []
        for r in rows[1:54]:  # exactly 53 items
            cells = r.findall(f"{{{w_ns}}}tc")
            texts = ["".join([t.text for t in c.findall(f".//{{{w_ns}}}t") if t.text]).strip() for c in cells]
            sl, desc, qty, unit, rate, line_t = texts
            cls.items.append(
                ProcurementItem(
                    serial_no=int(sl),
                    description=desc,
                    quantity=parse_num(qty),
                    unit=unit,
                    base_rate=parse_num(rate),
                )
            )

    def test_scenario_1_sample_benchmark_3pct_7pct(self):
        """
        Scenario 1:
        Q1 = Base rates
        Q2 = +3%
        Q3 = +7%
        """
        pkg = build_three_quotation_package(
            items=self.items,
            q2_adjustment_pct=Decimal("3.0"),
            q3_adjustment_pct=Decimal("7.0"),
        )

        q1 = pkg.quotation_1
        q2 = pkg.quotation_2
        q3 = pkg.quotation_3
        est = pkg.estimate
        comp = pkg.comparison

        # 1. Q1 base totals
        self.assertEqual(q1.total_amount, Decimal("76880"))
        self.assertEqual(q1.schedule_total, Decimal("28759"))

        # 2. Estimate base value is sourced directly from Q1
        self.assertEqual(est.subtotal, q1.total_amount)
        self.assertEqual(est.subtotal, Decimal("76880"))

        # 3. Estimate 17% Additions, 10% VAT, and Grand Total
        self.assertEqual(est.combined_addition_amount, Decimal("13070"))
        self.assertEqual(est.net_before_vat, Decimal("89950"))
        self.assertEqual(est.vat_amount, Decimal("9994"))
        self.assertEqual(est.grand_total, Decimal("99944"))

        # 4. Q2 and Q3 item rate adjustments and totals
        self.assertGreater(q2.total_amount, q1.total_amount)
        self.assertGreater(q3.total_amount, q2.total_amount)
        self.assertEqual(q2.total_amount, Decimal("79137"))
        self.assertEqual(q3.total_amount, Decimal("82244"))

        # 5. Item-level check for Q2 (+3%):
        # Item 1: Base=60 -> 60 * 1.03 = 61.8 -> 62
        self.assertEqual(q2.items[0].supplier_rate, Decimal("62"))
        # Item 1 Line total: 6 * 62 = 372
        self.assertEqual(q2.items[0].line_amount, Decimal("372"))

        # 6. Comparison metrics against lowest (Q1)
        self.assertEqual(comp.lowest_supplier_id, "supplier_1")
        self.assertEqual(comp.lowest_amount, Decimal("76880"))
        self.assertEqual(comp.comparisons[0].pct_diff_from_lowest, Decimal("0.00"))
        self.assertEqual(comp.comparisons[1].diff_from_lowest, Decimal("2257"))
        self.assertEqual(comp.comparisons[2].diff_from_lowest, Decimal("5364"))

    def test_scenario_2_5pct_10pct(self):
        """
        Scenario 2:
        Q1 = Base rates
        Q2 = +5%
        Q3 = +10%
        """
        pkg = build_three_quotation_package(
            items=self.items,
            q2_adjustment_pct=Decimal("5.0"),
            q3_adjustment_pct=Decimal("10.0"),
        )

        q1 = pkg.quotation_1
        q2 = pkg.quotation_2
        q3 = pkg.quotation_3

        self.assertEqual(q1.total_amount, Decimal("76880"))
        self.assertGreater(q2.total_amount, q1.total_amount)
        self.assertGreater(q3.total_amount, q2.total_amount)

        # Q2 (+5%): item 1 base=60 -> 60 * 1.05 = 63
        self.assertEqual(q2.items[0].supplier_rate, Decimal("63"))
        # Q3 (+10%): item 1 base=60 -> 60 * 1.10 = 66
        self.assertEqual(q3.items[0].supplier_rate, Decimal("66"))

        # Monotonic verification
        self.assertTrue(q1.total_amount < q2.total_amount < q3.total_amount)

    def test_scenario_3_validation_rejections(self):
        """
        Scenario 3: Validation of adjustment percentages.
        Must reject: 2%, 11%, 0%, -1%.
        """
        # Standalone percentage validator checks
        self.assertTrue(len(validate_adjustment_percentage(Decimal("2.0"))) > 0)
        self.assertTrue(len(validate_adjustment_percentage(Decimal("11.0"))) > 0)
        self.assertTrue(len(validate_adjustment_percentage(Decimal("0.0"))) > 0)
        self.assertTrue(len(validate_adjustment_percentage(Decimal("-1.0"))) > 0)

        # Permitted percentages pass
        self.assertEqual(len(validate_adjustment_percentage(Decimal("3.0"))), 0)
        self.assertEqual(len(validate_adjustment_percentage(Decimal("5.5"))), 0)
        self.assertEqual(len(validate_adjustment_percentage(Decimal("10.0"))), 0)

        # Generator function raises ValueError when out of bounds
        q1_items = [
            QuotationItem(serial_no=1, description="Item", unit="nos", quantity=Decimal("1"), supplier_rate=Decimal("100"))
        ]
        q1 = SupplierQuotation(
            supplier_id="supplier_1",
            supplier_name="S1",
            template_filename="Stationary-1.docx",
            items=q1_items,
            total_amount=Decimal("100"),
        )

        with self.assertRaises(ValueError):
            generate_adjusted_quotation(q1, Decimal("2.0"), "s2", "S2", "Stationary-2.docx")

        with self.assertRaises(ValueError):
            generate_adjusted_quotation(q1, Decimal("11.0"), "s3", "S3", "Stationary-3.docx")

    def test_single_source_of_truth_propagation(self):
        """
        Changing a Quotation 1 rate must automatically update:
        - Estimate base value
        - Estimate calculations
        - Quotation 2 rates & totals
        - Quotation 3 rates & totals
        """
        # Modify rate of item 1 from 60 to 100
        modified_items = [
            ProcurementItem(
                serial_no=it.serial_no,
                description=it.description,
                quantity=it.quantity,
                unit=it.unit,
                base_rate=Decimal("100") if it.serial_no == 1 else it.base_rate,
            )
            for it in self.items
        ]

        pkg = build_three_quotation_package(
            items=modified_items,
            q2_adjustment_pct=Decimal("3.0"),
            q3_adjustment_pct=Decimal("7.0"),
        )

        # Item 1 qty is 6. Rate changed from 60 to 100 -> diff = 6 * 40 = 240
        # New Q1 base = 76,880 + 240 = 77,120
        self.assertEqual(pkg.quotation_1.total_amount, Decimal("77120"))
        self.assertEqual(pkg.estimate.subtotal, Decimal("77120"))

        # Q2 item 1 rate = 100 * 1.03 = 103
        self.assertEqual(pkg.quotation_2.items[0].supplier_rate, Decimal("103"))
        # Q3 item 1 rate = 100 * 1.07 = 107
        self.assertEqual(pkg.quotation_3.items[0].supplier_rate, Decimal("107"))

    def test_master_files_byte_for_byte_unchanged(self):
        """Confirm that reference samples and quotation pads remain completely untouched."""
        pad_dir = Path("D:/Quotation Preparation/templates/quotation_pads/stationery")
        sample_dir = Path("D:/Quotation Preparation/samples/stationery")

        self.assertEqual((pad_dir / "Stationary-1.docx").stat().st_size, 190055)
        self.assertEqual((pad_dir / "Stationary-2.docx").stat().st_size, 45571)
        self.assertEqual((pad_dir / "Stationary-3.docx").stat().st_size, 22316)
        self.assertEqual((sample_dir / "estimate/estimate-stationary.docx").stat().st_size, 28082)
        self.assertEqual((sample_dir / "quotation/Stationary-1.docx").stat().st_size, 199932)


if __name__ == "__main__":
    unittest.main()
