"""
Unit Tests for the Procurement Calculation Engine.

Verifies:
1. Estimate calculations using verified reference data (Subtotal=76,880, 17%=13,070, VAT=9,994, Grand Total=99,944).
2. Individual component calculations (Profit 10%, Establishment 2%, Income Tax 5%).
3. Centralized rounding policy.
4. Quotation schedule totals.
5. Planning/simulation rate adjustments.
6. Quotation comparative analytics.
"""

import unittest
from decimal import Decimal
from src.core.models import ProcurementItem, QuotationItem, SupplierQuotation
from src.core.calculator import (
    calculate_line_total,
    calculate_estimate_subtotal,
    calculate_profit,
    calculate_establishment_cost,
    calculate_income_tax,
    calculate_combined_addition,
    calculate_gross_inclusive_vat,
    calculate_estimate,
    calculate_quotation_total,
    compare_quotations,
    simulate_quotation_rates,
    round_monetary,
)


class TestCalculator(unittest.TestCase):

    def setUp(self):
        # Sample items that produce subtotal of 76,880
        # For simplicity, testing with items summing to 76,880 directly
        self.sample_subtotal = Decimal("76880")
        self.sample_items = [
            ProcurementItem(serial_no=1, description="Item A", quantity=Decimal("10"), unit="nos", base_rate=Decimal("5000")),
            ProcurementItem(serial_no=2, description="Item B", quantity=Decimal("20"), unit="nos", base_rate=Decimal("1344")),
        ]  # 50,000 + 26,880 = 76,880

    def test_line_total_calculation(self):
        """Line Total = Quantity × Base Rate."""
        self.assertEqual(calculate_line_total(Decimal("10"), Decimal("500")), Decimal("5000"))
        self.assertEqual(calculate_line_total(Decimal("2.5"), Decimal("100")), Decimal("250.0"))

    def test_estimate_subtotal(self):
        """Estimate Subtotal = SUM(Line Totals)."""
        subtotal = calculate_estimate_subtotal(self.sample_items)
        self.assertEqual(subtotal, Decimal("76880"))

    def test_estimate_components_sample_match(self):
        """
        Verify exact reproduction of sample values:
        Subtotal: 76,880
        Profit (10%): 7,688
        Establishment (2%): 1,538
        Income Tax (5%): 3,844
        Combined (17%): 13,070
        VAT (10% gross inclusive): 9,994
        Grand Total: 99,944
        """
        summary = calculate_estimate(self.sample_items)

        self.assertEqual(summary.subtotal, Decimal("76880"))
        self.assertEqual(summary.profit_amount, Decimal("7688"))
        self.assertEqual(summary.establishment_amount, Decimal("1538"))
        self.assertEqual(summary.income_tax_amount, Decimal("3844"))
        self.assertEqual(summary.combined_addition_amount, Decimal("13070"))
        self.assertEqual(summary.net_before_vat, Decimal("89950"))
        self.assertEqual(summary.vat_amount, Decimal("9994"))
        self.assertEqual(summary.grand_total, Decimal("99944"))

    def test_gross_inclusive_vat_formula(self):
        """
        Gross-inclusive 10% VAT:
        Net = 89,950
        Grand Total = round(89,950 / 0.90) = 99,944
        VAT = 99,944 - 89,950 = 9,994 (which is 10% of Grand Total)
        """
        net = Decimal("89950")
        grand_total, vat = calculate_gross_inclusive_vat(net, Decimal("0.10"))
        self.assertEqual(grand_total, Decimal("99944"))
        self.assertEqual(vat, Decimal("9994"))
        self.assertEqual(net + vat, grand_total)

    def test_quotation_total_unit_schedule(self):
        """Quotation total = SUM(Supplier Unit Rates)."""
        q_items = [
            QuotationItem(serial_no=1, description="Item 1", unit="nos", supplier_rate=Decimal("1500")),
            QuotationItem(serial_no=2, description="Item 2", unit="nos", supplier_rate=Decimal("2500")),
            QuotationItem(serial_no=3, description="Item 3", unit="nos", supplier_rate=Decimal("750")),
        ]
        total = calculate_quotation_total(q_items)
        self.assertEqual(total, Decimal("4750"))

    def test_quotation_simulation_adjustment(self):
        """
        Simulation rate adjustment:
        Base = 1000, Adjustment = 5% -> Result = 1050
        """
        base_items = [
            ProcurementItem(serial_no=1, description="Widget", quantity=Decimal("1"), unit="nos", base_rate=Decimal("1000")),
        ]
        sim_quote = simulate_quotation_rates(
            base_items=base_items,
            adjustment_pct=5.0,
            supplier_id="supplier_sim",
            supplier_name="Simulation Supplier",
            template_filename="Stationary-2.docx",
        )
        self.assertEqual(sim_quote.items[0].supplier_rate, Decimal("1050"))
        self.assertEqual(sim_quote.total_amount, Decimal("1050"))
        self.assertTrue(sim_quote.is_simulation)
        self.assertIn("SIMULATION", sim_quote.simulation_label)

    def test_quotation_comparison(self):
        """Test mathematical comparison against lowest quotation."""
        q1 = SupplierQuotation(
            supplier_id="supplier_1",
            supplier_name="Supplier One",
            quotation_no="Q1-101",
            template_filename="Stationary-1.docx",
            total_amount=Decimal("100000"),
        )
        q2 = SupplierQuotation(
            supplier_id="supplier_2",
            supplier_name="Supplier Two",
            quotation_no="Q2-202",
            template_filename="Stationary-2.docx",
            total_amount=Decimal("103000"),
        )
        q3 = SupplierQuotation(
            supplier_id="supplier_3",
            supplier_name="Supplier Three",
            quotation_no="Q3-303",
            template_filename="Stationary-3.docx",
            total_amount=Decimal("107000"),
        )

        comp = compare_quotations([q1, q2, q3])
        self.assertEqual(comp.lowest_supplier_id, "supplier_1")
        self.assertEqual(comp.lowest_amount, Decimal("100000"))

        # Verify Q1 metrics
        c1 = comp.comparisons[0]
        self.assertTrue(c1.is_lowest)
        self.assertEqual(c1.diff_from_lowest, Decimal("0"))
        self.assertEqual(c1.pct_diff_from_lowest, Decimal("0.00"))

        # Verify Q2 metrics (+3%)
        c2 = comp.comparisons[1]
        self.assertFalse(c2.is_lowest)
        self.assertEqual(c2.diff_from_lowest, Decimal("3000"))
        self.assertEqual(c2.pct_diff_from_lowest, Decimal("3.00"))

        # Verify Q3 metrics (+7%)
        c3 = comp.comparisons[2]
        self.assertFalse(c3.is_lowest)
        self.assertEqual(c3.diff_from_lowest, Decimal("7000"))
        self.assertEqual(c3.pct_diff_from_lowest, Decimal("7.00"))


if __name__ == "__main__":
    unittest.main()
