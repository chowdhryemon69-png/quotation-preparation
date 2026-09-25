"""
Unit tests for Draft Storage and UI Draft Management.

Tests:
1. JSON schema validation (versioned, line items, error handling)
2. Serialization and deserialization of ProcurementRecord
3. Persistence: save_draft and load_draft round-trip
4. Error resilience: malformed JSON, missing files, corrupted schemas
5. Validation of the 14-item General Supply seed draft
6. ProcurementEntryWindow draft integration (Save Draft, Load Draft, New/Clear)
"""

import json
import tempfile
import unittest
from pathlib import Path
from decimal import Decimal
from unittest.mock import patch, MagicMock

import tkinter as tk

from src.core.models import ProcurementItem, ProcurementRecord
from src.core.calculator import calculate_estimate
from src.core.draft_storage import (
    save_draft,
    load_draft,
    validate_draft_dict,
    procurement_record_to_draft_dict,
    draft_dict_to_procurement_record,
    ensure_drafts_dir,
    CURRENT_DRAFT_VERSION,
)
from src.ui.main_window import ProcurementEntryWindow


class TestDraftStorage(unittest.TestCase):
    """Tests for core draft storage serialization and file I/O."""

    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.drafts_dir = Path(self.temp_dir.name)

    def tearDown(self):
        self.temp_dir.cleanup()

    def test_schema_validation_valid(self):
        valid_data = {
            "version": 1,
            "date": "2026-09-24",
            "title": "Paint Supply Estimate",
            "procurement_type": "Stores",
            "procurement_subtype": "General",
            "items": [
                {
                    "serial_no": 1,
                    "description": "Enamel Paint",
                    "specification": "White 3.64L",
                    "unit": "Litre",
                    "quantity": "36.4",
                    "unit_rate": "540",
                }
            ],
            "metadata": {},
        }
        is_valid, errors = validate_draft_dict(valid_data)
        self.assertTrue(is_valid)
        self.assertEqual(len(errors), 0)

    def test_schema_validation_invalid(self):
        # Non-dict
        is_valid, errors = validate_draft_dict("not-a-dict")
        self.assertFalse(is_valid)

        # Missing required fields
        is_valid, errors = validate_draft_dict({"version": 1})
        self.assertFalse(is_valid)
        self.assertTrue(any("date" in e for e in errors))
        self.assertTrue(any("title" in e for e in errors))
        self.assertTrue(any("procurement_type" in e for e in errors))

        # Invalid item quantity/rate
        invalid_item_data = {
            "version": 1,
            "date": "2026-09-24",
            "title": "Invalid Item Test",
            "procurement_type": "Stores",
            "items": [
                {
                    "serial_no": 1,
                    "description": "",
                    "quantity": "-5",
                    "unit_rate": "abc",
                }
            ],
        }
        is_valid, errors = validate_draft_dict(invalid_item_data)
        self.assertFalse(is_valid)
        self.assertTrue(any("missing a description" in e for e in errors))
        self.assertTrue(any("non-positive quantity" in e for e in errors))
        self.assertTrue(any("invalid numeric rate" in e for e in errors))

    def test_serialization_round_trip(self):
        items = [
            ProcurementItem(
                serial_no=1,
                description="Red Oxide Primer",
                specification="Solvent-based alkyd",
                quantity=Decimal("109.2"),
                unit="Litre",
                base_rate=Decimal("400"),
            ),
            ProcurementItem(
                serial_no=2,
                description="Water Sealer",
                specification="Siliconate repellent",
                quantity=Decimal("14.56"),
                unit="Litre",
                base_rate=Decimal("298"),
            ),
        ]
        original_record = ProcurementRecord(
            date="2026-09-24",
            title="Primer and Sealer Procurement",
            procurement_type="Stores",
            procurement_subtype="General",
            items=items,
            metadata={"notes": "Priority order"},
        )

        draft_dict = procurement_record_to_draft_dict(original_record)
        self.assertEqual(draft_dict["version"], CURRENT_DRAFT_VERSION)
        self.assertEqual(len(draft_dict["items"]), 2)
        self.assertEqual(draft_dict["items"][0]["quantity"], "109.2")
        self.assertEqual(draft_dict["items"][0]["unit_rate"], "400")

        restored_record = draft_dict_to_procurement_record(draft_dict)
        self.assertEqual(restored_record.date, original_record.date)
        self.assertEqual(restored_record.title, original_record.title)
        self.assertEqual(restored_record.procurement_type, original_record.procurement_type)
        self.assertEqual(len(restored_record.items), 2)
        self.assertEqual(restored_record.items[0].quantity, Decimal("109.2"))
        self.assertEqual(restored_record.items[0].base_rate, Decimal("400"))
        self.assertEqual(restored_record.items[1].quantity, Decimal("14.56"))
        self.assertEqual(restored_record.items[1].base_rate, Decimal("298"))

    def test_save_and_load_draft_file(self):
        items = [
            ProcurementItem(
                serial_no=1,
                description="Dampshield",
                specification="PU-modified membrane",
                quantity=Decimal("7.28"),
                unit="Litre",
                base_rate=Decimal("445"),
            )
        ]
        record = ProcurementRecord(
            date="2026-09-24",
            title="Waterproofing Estimate",
            procurement_type="Stores",
            procurement_subtype="General",
            items=items,
        )

        target_file = self.drafts_dir / "subfolder" / "test_draft.json"
        saved_path = save_draft(record, target_file)
        self.assertTrue(saved_path.exists())

        loaded_record = load_draft(target_file)
        self.assertEqual(loaded_record.title, "Waterproofing Estimate")
        self.assertEqual(len(loaded_record.items), 1)
        self.assertEqual(loaded_record.items[0].description, "Dampshield")
        self.assertEqual(loaded_record.items[0].quantity, Decimal("7.28"))
        self.assertEqual(loaded_record.items[0].base_rate, Decimal("445"))

    def test_load_draft_file_not_found(self):
        missing_path = self.drafts_dir / "does_not_exist.json"
        with self.assertRaises(FileNotFoundError):
            load_draft(missing_path)

    def test_load_draft_corrupt_json(self):
        corrupt_file = self.drafts_dir / "corrupt.json"
        corrupt_file.write_text("{ incomplete json: ", encoding="utf-8")
        with self.assertRaises(ValueError):
            load_draft(corrupt_file)

    def test_general_supply_14_items_seed_draft(self):
        seed_path = Path("D:/Quotation Preparation/data/drafts/general_supply_14_items.json")
        self.assertTrue(seed_path.exists(), "Seed draft general_supply_14_items.json must exist on disk.")

        record = load_draft(seed_path)
        self.assertEqual(len(record.items), 14, "Draft must contain exactly 14 items.")
        self.assertEqual(record.procurement_type, "Stores")
        self.assertEqual(record.procurement_subtype, "General")

        # Verify key individual items
        item1 = record.items[0]
        self.assertEqual(item1.description, "Enamel Paint")
        self.assertEqual(item1.quantity, Decimal("36.4"))
        self.assertEqual(item1.base_rate, Decimal("540"))

        item10 = record.items[9]
        self.assertEqual(item10.description, "Red Oxide Primer")
        self.assertEqual(item10.quantity, Decimal("109.2"))
        self.assertEqual(item10.base_rate, Decimal("400"))

        item14 = record.items[13]
        self.assertEqual(item14.description, "Dampguard Supreme")
        self.assertEqual(item14.quantity, Decimal("7.28"))
        self.assertEqual(item14.base_rate, Decimal("1015"))

        # Verify dynamic recalculation on loaded draft
        summary = calculate_estimate(record.items)
        self.assertEqual(summary.subtotal, Decimal("204903"))
        self.assertEqual(summary.grand_total, Decimal("266374"))


class TestUIDraftIntegration(unittest.TestCase):
    """Tests for ProcurementEntryWindow Save / Load / New-Clear functionality."""

    def setUp(self):
        self.root = tk.Tk()
        self.root.withdraw()
        self.app = ProcurementEntryWindow(self.root)
        self.temp_dir = tempfile.TemporaryDirectory()
        self.temp_path = Path(self.temp_dir.name)

    def tearDown(self):
        self.temp_dir.cleanup()
        self.root.destroy()

    @patch("tkinter.messagebox.showinfo")
    def test_ui_save_draft_preserves_form_data(self, mock_msg):
        # Set specific form data
        self.app.var_date.set("2026-09-24")
        self.app.var_title.set("Testing Save Draft")
        self.app.set_item_count(2)
        self.app.set_row_data(0, "Item Alpha", "10", "150", "Nos", "Spec A")
        self.app.set_row_data(1, "Item Beta", "20", "250", "Box", "Spec B")

        save_target = self.temp_path / "test_ui_draft.json"
        saved = self.app.save_draft(file_path=str(save_target))
        self.assertIsNotNone(saved)
        self.assertTrue(save_target.exists())

        # Form data must remain 100% intact after save
        self.assertEqual(self.app.var_date.get(), "2026-09-24")
        self.assertEqual(self.app.var_title.get(), "Testing Save Draft")
        self.assertEqual(len(self.app.row_widgets), 2)
        row0 = self.app.get_row_data(0)
        self.assertEqual(row0["description"], "Item Alpha")
        self.assertEqual(row0["quantity"], "10")
        self.assertEqual(row0["unit_rate"], "150")

    @patch("tkinter.messagebox.showinfo")
    def test_ui_load_draft_populates_and_recalculates(self, mock_msg):
        seed_path = Path("D:/Quotation Preparation/data/drafts/general_supply_14_items.json")
        success = self.app.load_draft(file_path=str(seed_path))
        self.assertTrue(success)

        # 14 rows should be populated
        self.assertEqual(len(self.app.row_widgets), 14)
        self.assertEqual(self.app.var_item_count.get(), "14")
        self.assertEqual(self.app.var_type.get(), "Stores")
        self.assertEqual(self.app.var_subtype.get(), "General")

        # Row 1 check
        row1 = self.app.get_row_data(0)
        self.assertEqual(row1["description"], "Enamel Paint")
        self.assertEqual(row1["quantity"], "36.4")
        self.assertEqual(row1["unit_rate"], "540")
        self.assertEqual(row1["line_total"], "19,656")

        # Row 10 check
        row10 = self.app.get_row_data(9)
        self.assertEqual(row10["description"], "Red Oxide Primer")
        self.assertEqual(row10["quantity"], "109.2")
        self.assertEqual(row10["unit_rate"], "400")
        self.assertEqual(row10["line_total"], "43,680")

        # Summary check
        summary = self.app.get_summary()
        self.assertEqual(summary["base_value"], "204,903")
        self.assertEqual(summary["grand_total"], "266,374")
        self.assertIn("Two Lakh Sixty-Six Thousand Three Hundred Seventy-Four Taka Only", summary["in_words"])

    @patch("tkinter.messagebox.showerror")
    def test_ui_load_corrupt_draft_preserves_existing_data(self, mock_err):
        # Initial form state
        self.app.set_item_count(1)
        self.app.set_row_data(0, "Important Unsaved Item", "5", "1000")

        corrupt_file = self.temp_path / "broken.json"
        corrupt_file.write_text("{ corrupt }", encoding="utf-8")

        success = self.app.load_draft(file_path=str(corrupt_file))
        self.assertFalse(success)
        mock_err.assert_called_once()

        # Existing data must NOT be cleared
        self.assertEqual(len(self.app.row_widgets), 1)
        self.assertEqual(self.app.row_widgets[0]["var_desc"].get(), "Important Unsaved Item")
        self.assertEqual(self.app.row_widgets[0]["var_qty"].get(), "5")

    @patch("tkinter.messagebox.askyesno", return_value=False)
    def test_ui_new_clear_cancelled_preserves_data(self, mock_confirm):
        self.app.set_item_count(2)
        self.app.set_row_data(0, "Existing Data", "3", "500")

        result = self.app.new_clear()
        self.assertFalse(result)
        self.assertEqual(len(self.app.row_widgets), 2)
        self.assertEqual(self.app.row_widgets[0]["var_desc"].get(), "Existing Data")

    @patch("tkinter.messagebox.askyesno", return_value=True)
    def test_ui_new_clear_confirmed_resets_form(self, mock_confirm):
        self.app.set_item_count(10)
        self.app.set_row_data(0, "To be cleared", "3", "500")

        result = self.app.new_clear()
        self.assertTrue(result)
        self.assertEqual(len(self.app.row_widgets), 5)
        self.assertEqual(self.app.row_widgets[0]["var_desc"].get(), "")
        self.assertEqual(self.app.lbl_grand_total_val.cget("text"), "0")


if __name__ == "__main__":
    unittest.main()
