"""
Unit and Integration Tests for the Procurement Entry System (Step 2).

Verifies:
1. Creation and serialization of ProcurementRecord data model.
2. Proper storage of Date, Title, Type, Subtype, and Items.
3. Validation of Procurement Type and Subtype hierarchy (rejecting invalid combinations).
4. Item creation with decimal quantities (36.4, 25.48) and unit rates.
5. Precise line totals, base value, 17% additions, 10% VAT, and grand totals.
6. English amount-in-words conversion with South Asian numbering (Lakh, Crore).
7. UI dynamic row management (expanding, shrinking, data preservation).
8. Programmatic UI scenario tests (Tests A, B, C, D, E, F from Section 16).
"""

import unittest
import tkinter as tk
from decimal import Decimal
from datetime import datetime

from src.core.models import ProcurementItem, ProcurementRecord
from src.core.categories import (
    PROCUREMENT_CATEGORIES,
    get_procurement_types,
    get_procurement_subtypes,
    is_valid_procurement_type,
    is_valid_procurement_subtype,
)
from src.core.calculator import calculate_estimate
from src.core.english_words import amount_to_english_words
from src.core.validation import validate_procurement_record
from src.ui.main_window import ProcurementEntryWindow


class TestProcurementEntryModelAndValidation(unittest.TestCase):
    """Tests for core data models, categories, and validation rules."""

    def test_01_create_procurement_record(self):
        """Test valid ProcurementRecord creation with date, title, type, and subtype."""
        item1 = ProcurementItem(
            serial_no=1,
            description="Enamel Paint",
            specification="Color: White Pack Size: 3.64 ltr",
            quantity=Decimal("36.4"),
            unit="Litre",
            base_rate=Decimal("540"),
        )
        record = ProcurementRecord(
            date="2026-09-24",
            title='Official Cost Estimate for "Procurement of Paints, Thinner, Red Oxide Primer, etc."',
            procurement_type="Stores",
            procurement_subtype="General",
            items=[item1],
        )

        self.assertEqual(record.date, "2026-09-24")
        self.assertIn("Paints", record.title)
        self.assertEqual(record.procurement_type, "Stores")
        self.assertEqual(record.procurement_subtype, "General")
        self.assertEqual(len(record.items), 1)
        self.assertEqual(record.items[0].specification, "Color: White Pack Size: 3.64 ltr")
        self.assertEqual(record.items[0].line_total, Decimal("19656.0"))

    def test_02_procurement_categories_and_subtypes(self):
        """Verify configured procurement categories and subtype lookup."""
        types = get_procurement_types()
        self.assertIn("Stores", types)
        self.assertIn("R&M", types)
        self.assertIn("Furniture", types)
        self.assertIn("Stationery", types)

        # Stores subtypes
        stores_sub = get_procurement_subtypes("Stores")
        self.assertEqual(stores_sub, ["General", "Battery", "Fuel", "Furniture", "Other"])

        # R&M subtypes
        rm_sub = get_procurement_subtypes("R&M")
        self.assertEqual(rm_sub, ["Vehicle", "Heavy Vehicle", "Powerhouse", "Other"])

        # Validation helpers
        self.assertTrue(is_valid_procurement_type("Stores"))
        self.assertTrue(is_valid_procurement_subtype("Stores", "General"))
        self.assertFalse(is_valid_procurement_subtype("Stores", "Vehicle"))  # Belongs to R&M

    def test_03_validation_rejects_invalid_type_and_subtype(self):
        """Reject invalid procurement type or mismatching subtype."""
        item = ProcurementItem(serial_no=1, description="Sample Item", quantity=Decimal("1"), unit="Nos", base_rate=Decimal("100"))

        # Invalid Type
        rec_invalid_type = ProcurementRecord(
            date="2026-09-24",
            title="Sample Title",
            procurement_type="SpaceTravel",
            procurement_subtype="General",
            items=[item],
        )
        is_valid, errors = validate_procurement_record(rec_invalid_type)
        self.assertFalse(is_valid)
        self.assertTrue(any("Invalid procurement type" in e for e in errors))

        # Mismatching Subtype
        rec_mismatch = ProcurementRecord(
            date="2026-09-24",
            title="Sample Title",
            procurement_type="Stores",
            procurement_subtype="Vehicle",  # Belongs to R&M, not Stores
            items=[item],
        )
        is_valid2, errors2 = validate_procurement_record(rec_mismatch)
        self.assertFalse(is_valid2)
        self.assertTrue(any("Invalid sub-type" in e for e in errors2))

    def test_04_validation_requires_title_date_and_items(self):
        """Validation requires title, valid date, and at least one item."""
        # Empty title caught by Pydantic schema validation
        with self.assertRaises(Exception):
            ProcurementRecord(
                date="2026-09-24",
                title="",
                procurement_type="Stores",
                procurement_subtype="General",
                items=[ProcurementItem(serial_no=1, description="Item", quantity=Decimal("1"), unit="Nos", base_rate=Decimal("100"))],
            )

        # Empty items caught by domain validation
        rec_no_items = ProcurementRecord(
            date="2026-09-24",
            title="Valid Title",
            procurement_type="Stores",
            procurement_subtype="General",
            items=[],
        )
        is_valid, errors = validate_procurement_record(rec_no_items)
        self.assertFalse(is_valid)
        self.assertTrue(any("At least one procurement item" in e for e in errors))

        # Invalid date format
        rec_bad_date = ProcurementRecord(
            date="not-a-date",
            title="Valid Title",
            procurement_type="Stores",
            procurement_subtype="General",
            items=[ProcurementItem(serial_no=1, description="Item", quantity=Decimal("1"), unit="Nos", base_rate=Decimal("100"))],
        )
        is_valid2, errors2 = validate_procurement_record(rec_bad_date)
        self.assertFalse(is_valid2)
        self.assertTrue(any("invalid" in e.lower() for e in errors2))

    def test_05_decimal_quantities_and_calculations(self):
        """Test decimal quantities (36.4, 25.48) and full estimate calculation breakdown."""
        items = [
            ProcurementItem(serial_no=1, description="Paint White", quantity=Decimal("36.4"), unit="Litre", base_rate=Decimal("540")),
            ProcurementItem(serial_no=2, description="Paint Blue", quantity=Decimal("25.48"), unit="Litre", base_rate=Decimal("540")),
            ProcurementItem(serial_no=3, description="Thinner", quantity=Decimal("80.0"), unit="Litre", base_rate=Decimal("305")),
        ]

        # Line totals
        self.assertEqual(items[0].line_total, Decimal("19656.0"))
        self.assertEqual(items[1].line_total, Decimal("13759.20"))
        self.assertEqual(items[2].line_total, Decimal("24400.0"))

        summary = calculate_estimate(items)
        # Subtotal: 19656 + 13759 + 24400 = 57,815
        self.assertEqual(summary.subtotal, Decimal("57815"))
        # 17% Additions: 10% Profit (5782) + 2% Overhead (1156) + 5% AIT (2891) = 9829
        self.assertEqual(summary.profit_amount, Decimal("5782"))
        self.assertEqual(summary.establishment_amount, Decimal("1156"))
        self.assertEqual(summary.income_tax_amount, Decimal("2891"))
        self.assertEqual(summary.combined_addition_amount, Decimal("9829"))
        # Net before VAT: 57815 + 9829 = 67644
        self.assertEqual(summary.net_before_vat, Decimal("67644"))
        # Grand Total: round(67644 / 0.90) = 75160
        self.assertEqual(summary.grand_total, Decimal("75160"))
        # VAT: round(75160 * 0.10) = 7516
        self.assertEqual(summary.vat_amount, Decimal("7516"))

    def test_06_english_amount_to_words(self):
        """Test English amount to words using South Asian numbering (Lakh, Crore)."""
        self.assertEqual(
            amount_to_english_words(298093),
            "Two Lakh Ninety-Eight Thousand Ninety-Three Taka Only."
        )
        self.assertEqual(
            amount_to_english_words(148800),
            "One Lakh Forty-Eight Thousand Eight Hundred Taka Only."
        )
        self.assertEqual(
            amount_to_english_words(5000),
            "Five Thousand Taka Only."
        )


class TestProcurementEntryUI(unittest.TestCase):
    """Tests for UI behavior and manual verification scenarios (Tests A to F)."""

    def setUp(self):
        self.root = tk.Tk()
        self.root.withdraw()  # Headless mode: no window shown during tests
        self.window = ProcurementEntryWindow(root=self.root)

    def tearDown(self):
        self.root.destroy()

    def test_07_scenario_a_type_and_subtype_cascade(self):
        """
        Test A:
        Select Type: Stores -> Sub-type: General
        Change to Type: R&M -> Subtypes change to: Vehicle, Heavy Vehicle, Powerhouse, Other
        """
        # Initially Stores
        self.assertEqual(self.window.var_type.get(), "Stores")
        self.assertEqual(self.window.var_subtype.get(), "General")

        # Change to R&M
        self.window.set_procurement_type("R&M")
        self.assertEqual(self.window.var_type.get(), "R&M")
        subtypes = list(self.window.cmb_subtype.cget("values"))
        self.assertEqual(subtypes, ["Vehicle", "Heavy Vehicle", "Powerhouse", "Other"])
        self.assertEqual(self.window.var_subtype.get(), "Vehicle")

    def test_08_scenario_b_set_number_of_items(self):
        """
        Test B:
        Set Number of Items: 3
        Verify exactly 3 editable rows appear.
        """
        self.window.set_item_count(3)
        self.assertEqual(len(self.window.row_widgets), 3)
        self.assertEqual(self.window.var_item_count.get(), "3")
        for i in range(3):
            self.assertEqual(self.window.row_widgets[i]["serial_no"], i + 1)
            self.assertEqual(self.window.row_widgets[i]["lbl_sl"].cget("text"), str(i + 1))

    def test_09_scenarios_c_d_e_reactive_calculation(self):
        """
        Test C, D, E:
        Test C: Description: Test Item, Unit: Pcs, Quantity: 5, Unit Rate: 1000 -> Total = 5,000
        Test D: Change Quantity to 7 -> Total = 7,000
        Test E: Change Unit Rate to 1,200 -> Total = 8,400
        """
        self.window.set_item_count(1)

        # Test C: 5 @ 1000 = 5,000
        self.window.set_row_data(0, description="Test Item", quantity=5, unit_rate=1000, unit="Pcs")
        self.assertEqual(self.window.row_widgets[0]["var_total"].get(), "5,000")
        self.assertEqual(self.window.lbl_base_val.cget("text"), "5,000")

        # Test D: Change quantity to 7 -> 7 @ 1000 = 7,000
        self.window.row_widgets[0]["var_qty"].set("7")
        self.window.recalculate()
        self.assertEqual(self.window.row_widgets[0]["var_total"].get(), "7,000")
        self.assertEqual(self.window.lbl_base_val.cget("text"), "7,000")

        # Test E: Change unit rate to 1200 -> 7 @ 1200 = 8,400
        self.window.row_widgets[0]["var_rate"].set("1200")
        self.window.recalculate()
        self.assertEqual(self.window.row_widgets[0]["var_total"].get(), "8,400")
        self.assertEqual(self.window.lbl_base_val.cget("text"), "8,400")

        # Verify live estimate additions for 8,400:
        # Profit (10%): 840, Overhead (2%): 168, AIT (5%): 420 -> Net: 9,828
        # Grand Total: round(9828 / 0.9) = 10,920. VAT: 1092
        summary = self.window.get_summary()
        self.assertEqual(summary["profit"], "840")
        self.assertEqual(summary["overhead"], "168")
        self.assertEqual(summary["ait"], "420")
        self.assertEqual(summary["vat"], "1,092")
        self.assertEqual(summary["grand_total"], "10,920")
        self.assertIn("Ten Thousand Nine Hundred Twenty Taka Only.", summary["in_words"])

    def test_10_scenario_f_dynamic_row_count_data_preservation(self):
        """
        Test F:
        Change number of items from 3 to 5 -> 5 rows appear, first 3 rows remain.
        Then change 5 to 2 -> first 2 rows remain.
        """
        self.window.set_item_count(3)
        self.window.set_row_data(0, description="Row 1 Data", quantity=10, unit_rate=100)
        self.window.set_row_data(1, description="Row 2 Data", quantity=20, unit_rate=200)
        self.window.set_row_data(2, description="Row 3 Data", quantity=30, unit_rate=300)

        # Expand: 3 -> 5
        self.window.set_item_count(5)
        self.assertEqual(len(self.window.row_widgets), 5)
        # Verify first 3 rows preserved
        self.assertEqual(self.window.row_widgets[0]["var_desc"].get(), "Row 1 Data")
        self.assertEqual(self.window.row_widgets[0]["var_qty"].get(), "10")
        self.assertEqual(self.window.row_widgets[1]["var_desc"].get(), "Row 2 Data")
        self.assertEqual(self.window.row_widgets[2]["var_desc"].get(), "Row 3 Data")
        # Verify new rows exist and are blank
        self.assertEqual(self.window.row_widgets[3]["var_desc"].get(), "")
        self.assertEqual(self.window.row_widgets[4]["var_desc"].get(), "")

        # Shrink: 5 -> 2
        self.window.set_item_count(2)
        self.assertEqual(len(self.window.row_widgets), 2)
        # Verify first 2 rows preserved
        self.assertEqual(self.window.row_widgets[0]["var_desc"].get(), "Row 1 Data")
        self.assertEqual(self.window.row_widgets[1]["var_desc"].get(), "Row 2 Data")


if __name__ == "__main__":
    unittest.main()
