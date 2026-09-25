"""
Unit tests for Output Manager Module.

Tests:
1. Windows folder name sanitization (illegal characters, control characters, dots, spaces).
2. Windows reserved device names (CON, PRN, AUX, NUL, COM1-9, LPT1-9).
3. Fallback for empty or whitespace titles.
4. Maximum length capping and clean boundary trimming.
5. Title-based procurement output directory generation.
6. Standard document output path helpers (Estimate, Quotation, Bazar Committee Order).
"""

import tempfile
import unittest
from pathlib import Path

from src.core.output_manager import (
    sanitize_folder_name,
    get_procurement_output_dir,
    get_estimate_output_path,
    get_quotation_output_path,
    get_bazar_committee_order_output_path,
    get_egp_tech_spec_output_path,
    get_egp_price_schedule_output_path,
    get_egp_boq_output_path,
    ESTIMATE_FILENAME,
    QUOTATION_FILENAME,
    BAZAR_COMMITTEE_ORDER_FILENAME,
)


class TestOutputManager(unittest.TestCase):
    """Test suite for output folder and path management."""

    def test_01_sanitize_normal_title(self):
        """Standard valid procurement titles should remain clean and readable."""
        title = "Procurement of General Office Stationery 2026"
        sanitized = sanitize_folder_name(title)
        self.assertEqual(sanitized, "Procurement of General Office Stationery 2026")

    def test_02_sanitize_illegal_windows_characters(self):
        """Illegal characters < > : " / \\ | ? * should be replaced with underscores."""
        title = 'Procurement <2026>: "Paints", Tools / Hardware | Misc * ?'
        sanitized = sanitize_folder_name(title)
        for illegal_char in '<>:"/\\|?*':
            self.assertNotIn(illegal_char, sanitized)
        # Should not have multiple consecutive underscores
        self.assertNotIn("__", sanitized)

    def test_03_sanitize_trailing_dots_and_spaces(self):
        """Windows folders cannot end in dots or whitespace."""
        title = "  Procurement of Vehicle Tyres . . .  "
        sanitized = sanitize_folder_name(title)
        self.assertEqual(sanitized, "Procurement of Vehicle Tyres")
        self.assertFalse(sanitized.endswith("."))
        self.assertFalse(sanitized.endswith(" "))
        self.assertFalse(sanitized.startswith(" "))

    def test_04_sanitize_control_characters(self):
        """ASCII control characters (0-31) must be stripped."""
        title = "Procurement\x00\x08 of\x1f Heavy\r\n Machinery"
        sanitized = sanitize_folder_name(title)
        self.assertEqual(sanitized, "Procurement of Heavy Machinery")

    def test_05_sanitize_windows_reserved_names(self):
        """Windows device names (CON, PRN, AUX, NUL, COM1, LPT1, etc.) must be escaped."""
        for reserved in ["CON", "con", "PRN", "aux", "NUL", "COM1", "LPT9"]:
            sanitized = sanitize_folder_name(reserved)
            self.assertTrue(sanitized.endswith("_dir"), f"Failed for reserved name: {reserved}")

    def test_06_sanitize_empty_or_whitespace_fallback(self):
        """Empty or whitespace-only titles must fallback to Untitled_Procurement."""
        self.assertEqual(sanitize_folder_name(""), "Untitled_Procurement")
        self.assertEqual(sanitize_folder_name("   "), "Untitled_Procurement")
        self.assertEqual(sanitize_folder_name(None), "Untitled_Procurement")
        self.assertEqual(sanitize_folder_name("..."), "Untitled_Procurement")

    def test_07_sanitize_length_capping(self):
        """Sanitizer caps length without leaving trailing spaces or dots."""
        long_title = "A" * 200
        sanitized = sanitize_folder_name(long_title, max_length=120)
        self.assertEqual(len(sanitized), 120)

        # Truncation ending with space/dot is cleaned
        long_with_spaces = ("Word " * 40).strip()
        sanitized_words = sanitize_folder_name(long_with_spaces, max_length=50)
        self.assertLessEqual(len(sanitized_words), 50)
        self.assertFalse(sanitized_words.endswith(" "))

    def test_08_get_procurement_output_dir(self):
        """Verify output directory creation under title name."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            base = Path(tmp_dir)
            title = 'Procurement of Lubricants: Batch #1 (Stores/General)'
            out_dir = get_procurement_output_dir(title, base_output_dir=base, create_if_missing=True)

            self.assertTrue(out_dir.exists())
            self.assertTrue(out_dir.is_dir())
            self.assertEqual(out_dir.parent, base)
            # Folder name contains safe representation
            self.assertIn("Lubricants", out_dir.name)
            self.assertNotIn(":", out_dir.name)
            self.assertNotIn("/", out_dir.name)

    def test_09_standard_output_paths(self):
        """Verify standard document filenames in the title output folder."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            base = Path(tmp_dir)
            title = "Stationery Procurement 2026"

            est_path = get_estimate_output_path(title, base_output_dir=base)
            self.assertEqual(est_path.name, ESTIMATE_FILENAME)
            self.assertEqual(est_path.name, "Estimate.docx")

            quot_single = get_quotation_output_path(title, base_output_dir=base)
            self.assertEqual(quot_single.name, QUOTATION_FILENAME)
            self.assertEqual(quot_single.name, "Quotation.docx")

            quot_1 = get_quotation_output_path(title, supplier_index=1, base_output_dir=base)
            self.assertEqual(quot_1.name, "Quotation_1.docx")

            bazar_path = get_bazar_committee_order_output_path(title, base_output_dir=base)
            self.assertEqual(bazar_path.name, BAZAR_COMMITTEE_ORDER_FILENAME)
            self.assertEqual(bazar_path.name, "Bazar_Committee_Order.docx")

            tech_path = get_egp_tech_spec_output_path(title, base_output_dir=base)
            self.assertEqual(tech_path.name, "eGP_Technical_Specification.csv")

            price_path = get_egp_price_schedule_output_path(title, base_output_dir=base)
            self.assertEqual(price_path.name, "eGP_Price_Schedule_of_Goods.csv")

            boq_path = get_egp_boq_output_path(title, base_output_dir=base)
            self.assertEqual(boq_path.name, "eGP_BOQ.csv")


if __name__ == "__main__":
    unittest.main()
