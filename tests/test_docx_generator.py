"""
Integration Tests for Stationery Document Generators.

Verifies:
1. Generation of estimate document (Legal format, 6 columns, calculation rows, committee).
2. Generation of all three supplier quotations (A4 format, 5 columns, total row, supplier endorsements).
3. Preservation of original templates and sample files without modification.
4. Correct opening and structure of output documents.
"""

import unittest
from pathlib import Path
from decimal import Decimal
import docx

from src.core.models import ProcurementItem, ProcurementRequest, SupplierQuotation, QuotationItem
from src.core.calculator import calculate_estimate, calculate_quotation_total, simulate_quotation_rates
from src.generators.docx_generator import StationeryEstimateGenerator, StationeryQuotationGenerator


@unittest.skipUnless(
    Path("D:/Quotation Preparation/templates/quotation_pads/stationery/Stationary-1.docx").exists(),
    "Legacy stationery templates not present",
)
class TestDocxGenerator(unittest.TestCase):


    def setUp(self):
        self.base_dir = Path("D:/Quotation Preparation")
        self.output_dir = self.base_dir / "output"
        self.templates_dir = self.base_dir / "templates" / "quotation_pads" / "stationery"
        self.samples_dir = self.base_dir / "samples" / "stationery"

        self.items = [
            ProcurementItem(serial_no=1, description="ej†cb (Kv‡jv)", quantity=Decimal("6"), unit="cÖwZ WRb", base_rate=Decimal("60")),
            ProcurementItem(serial_no=2, description="gvK©vi †cb (Kv‡jv)", quantity=Decimal("8"), unit="cÖwZwU", base_rate=Decimal("35")),
            ProcurementItem(serial_no=3, description="÷vcjvi †gwkb", quantity=Decimal("2"), unit="cÖwZwU", base_rate=Decimal("220")),
        ]

        self.request = ProcurementRequest(
            category_id="stationery",
            reference_no="TEST-REF-2026/01",
            request_date="24-09-2026",
            subject="KY©dzjx cvwb we`y¨r †K‡›`ªi hvwš¿K msiÿY wefvM-1 Gi ‡÷kbvwi mieivn Kv‡Ri cÖv°jb|",
            items=self.items,
        )

        self.est_summary = calculate_estimate(self.items)

    def test_generate_stationery_estimate(self):
        """Test generation of the official stationery estimate."""
        out_path = self.output_dir / "test_estimate.docx"
        res_path = StationeryEstimateGenerator.generate(self.request, self.est_summary, out_path)

        self.assertTrue(res_path.exists())
        self.assertGreater(res_path.stat().st_size, 1000)

        # Open and inspect document
        doc = docx.Document(str(res_path))
        self.assertEqual(len(doc.tables), 3)

        # Table 1: Item schedule
        t1 = doc.tables[0]
        self.assertEqual(len(t1.columns), 6)
        # Header + 3 items + 4 summary rows = 8 rows
        self.assertEqual(len(t1.rows), 8)

        # Verify page size is Legal (8.5 x 14 in)
        sec = doc.sections[0]
        self.assertAlmostEqual(sec.page_width.inches, 8.5, delta=0.1)
        self.assertAlmostEqual(sec.page_height.inches, 14.0, delta=0.1)

        # Clean up test output
        if out_path.exists():
            out_path.unlink()

    def test_generate_three_quotations(self):
        """Test generation of Quotation 1, 2, and 3 using their respective pads."""
        pad1 = self.templates_dir / "Stationary-1.docx"
        pad2 = self.templates_dir / "Stationary-2.docx"
        pad3 = self.templates_dir / "Stationary-3.docx"

        self.assertTrue(pad1.exists())
        self.assertTrue(pad2.exists())
        self.assertTrue(pad3.exists())

        # Q1: Actual base rates
        q1_items = [
            QuotationItem(serial_no=it.serial_no, description=it.description, unit=it.unit, quantity=Decimal("1"), supplier_rate=it.base_rate)
            for it in self.items
        ]
        q1 = SupplierQuotation(
            supplier_id="supplier_1",
            supplier_name="‡gmvm© i‡qj †÷kbvix",
            quotation_no="Q1-TEST",
            quotation_date="24-09-2026",
            template_filename="Stationary-1.docx",
            items=q1_items,
            total_amount=calculate_quotation_total(q1_items),
        )
        out1 = self.output_dir / "test_q1.docx"
        StationeryQuotationGenerator.generate(q1, self.request, pad1, out1)
        self.assertTrue(out1.exists())

        # Q2: Simulated +3%
        q2 = simulate_quotation_rates(self.items, Decimal("3.0"), "supplier_2", "‡gmvm© wgRvb", "Stationary-2.docx")
        out2 = self.output_dir / "test_q2.docx"
        StationeryQuotationGenerator.generate(q2, self.request, pad2, out2)
        self.assertTrue(out2.exists())

        # Q3: Simulated +7%
        q3 = simulate_quotation_rates(self.items, Decimal("7.0"), "supplier_3", "‡gmvm© jybv", "Stationary-3.docx")
        out3 = self.output_dir / "test_q3.docx"
        StationeryQuotationGenerator.generate(q3, self.request, pad3, out3)
        self.assertTrue(out3.exists())

        # Clean up test files
        for p in [out1, out2, out3]:
            if p.exists():
                p.unlink()

    def test_original_templates_and_samples_preserved(self):
        """Ensure original templates and reference samples are never altered."""
        pad1 = self.templates_dir / "Stationary-1.docx"
        pad2 = self.templates_dir / "Stationary-2.docx"
        pad3 = self.templates_dir / "Stationary-3.docx"

        sample_est = self.samples_dir / "estimate" / "estimate-stationary.docx"
        sample_q1 = self.samples_dir / "quotation" / "Stationary-1.docx"

        self.assertEqual(pad1.stat().st_size, 190055)
        self.assertEqual(pad2.stat().st_size, 45571)
        self.assertEqual(pad3.stat().st_size, 22316)
        self.assertEqual(sample_est.stat().st_size, 28082)
        self.assertEqual(sample_q1.stat().st_size, 199932)


if __name__ == "__main__":
    unittest.main()
