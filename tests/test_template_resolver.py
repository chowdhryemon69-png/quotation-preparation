"""
Unit tests for Centralized Template Resolver.

Tests:
1. Slug normalization for types and subtypes.
2. Estimate template resolution (Stores, R&M).
3. Quotation template resolution (7 standard combinations).
4. Bazar Committee Order template resolution (Stores, R&M).
5. Unified resolve_template_directory helper.
6. Template file discovery and availability checks.
7. Verification that all 11 reference sample directories exist.
"""

import tempfile
import unittest
from pathlib import Path

from src.core.template_resolver import (
    normalize_type_slug,
    normalize_subtype_slug,
    get_estimate_template,
    get_quotation_template,
    get_bazar_committee_order_template,
    resolve_template_directory,
    find_template_file,
    is_template_available,
    PROJECT_ROOT,
)


class TestTemplateResolver(unittest.TestCase):
    """Test suite for template resolver module."""

    def test_01_slug_normalization(self):
        """Verify type and subtype slug normalization handles case, punctuation, and spaces."""
        self.assertEqual(normalize_type_slug("Stores"), "stores")
        self.assertEqual(normalize_type_slug("R&M"), "r_and_m")
        self.assertEqual(normalize_type_slug("r&m"), "r_and_m")
        self.assertEqual(normalize_type_slug("R & M"), "r_and_m")

        self.assertEqual(normalize_subtype_slug("General"), "general")
        self.assertEqual(normalize_subtype_slug("Battery"), "battery")
        self.assertEqual(normalize_subtype_slug("Fuel"), "fuel")
        self.assertEqual(normalize_subtype_slug("Furniture"), "furniture")
        self.assertEqual(normalize_subtype_slug("Vehicle"), "vehicle")
        self.assertEqual(normalize_subtype_slug("Heavy Vehicle"), "heavy_vehicle")
        self.assertEqual(normalize_subtype_slug("Powerhouse"), "powerhouse")

    def test_02_estimate_template_paths(self):
        """Verify estimate template directory resolution for Stores and R&M."""
        stores_est = get_estimate_template("Stores")
        rm_est = get_estimate_template("R&M")

        self.assertEqual(stores_est, PROJECT_ROOT / "samples" / "estimate" / "stores")
        self.assertEqual(rm_est, PROJECT_ROOT / "samples" / "estimate" / "r_and_m")

    def test_03_quotation_template_paths(self):
        """Verify quotation template directory resolution for all 7 standard combinations."""
        # Stores
        self.assertEqual(
            get_quotation_template("Stores", "General"),
            PROJECT_ROOT / "samples" / "quotation" / "stores" / "general",
        )
        self.assertEqual(
            get_quotation_template("Stores", "Battery"),
            PROJECT_ROOT / "samples" / "quotation" / "stores" / "battery",
        )
        self.assertEqual(
            get_quotation_template("Stores", "Fuel"),
            PROJECT_ROOT / "samples" / "quotation" / "stores" / "fuel",
        )
        self.assertEqual(
            get_quotation_template("Stores", "Furniture"),
            PROJECT_ROOT / "samples" / "quotation" / "stores" / "furniture",
        )

        # R&M
        self.assertEqual(
            get_quotation_template("R&M", "Vehicle"),
            PROJECT_ROOT / "samples" / "quotation" / "r_and_m" / "vehicle",
        )
        self.assertEqual(
            get_quotation_template("R&M", "Heavy Vehicle"),
            PROJECT_ROOT / "samples" / "quotation" / "r_and_m" / "heavy_vehicle",
        )
        self.assertEqual(
            get_quotation_template("R&M", "Powerhouse"),
            PROJECT_ROOT / "samples" / "quotation" / "r_and_m" / "powerhouse",
        )

    def test_04_bazar_committee_order_paths(self):
        """Verify Bazar Committee Order template directory resolution."""
        stores_bazar = get_bazar_committee_order_template("Stores")
        rm_bazar = get_bazar_committee_order_template("R&M")

        self.assertEqual(stores_bazar, PROJECT_ROOT / "samples" / "bazar_committee_order" / "stores")
        self.assertEqual(rm_bazar, PROJECT_ROOT / "samples" / "bazar_committee_order" / "r_and_m")

    def test_05_unified_resolve_template_directory(self):
        """Verify unified resolve_template_directory helper."""
        est = resolve_template_directory("estimate", "Stores")
        self.assertEqual(est, PROJECT_ROOT / "samples" / "estimate" / "stores")

        quot = resolve_template_directory("quotation", "R&M", subtype="Vehicle")
        self.assertEqual(quot, PROJECT_ROOT / "samples" / "quotation" / "r_and_m" / "vehicle")

        bazar = resolve_template_directory("bazar_committee_order", "Stores")
        self.assertEqual(bazar, PROJECT_ROOT / "samples" / "bazar_committee_order" / "stores")

        # Quotation without subtype raises ValueError
        with self.assertRaises(ValueError):
            resolve_template_directory("quotation", "Stores")

        # Unknown doc_type raises ValueError
        with self.assertRaises(ValueError):
            resolve_template_directory("unknown_doc", "Stores")

    def test_06_template_discovery_and_availability(self):
        """Verify template file search and availability detection."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            tmp_path = Path(tmp_dir)

            # Initially empty -> unavailable
            self.assertFalse(is_template_available(tmp_path))
            self.assertIsNone(find_template_file(tmp_path))

            # Add dummy file that is not docx -> still unavailable
            (tmp_path / "notes.txt").write_text("hello")
            self.assertFalse(is_template_available(tmp_path))

            # Add dummy docx -> available
            dummy_docx = tmp_path / "sample.docx"
            dummy_docx.write_bytes(b"PK\x03\x04")
            self.assertTrue(is_template_available(tmp_path))
            self.assertEqual(find_template_file(tmp_path), dummy_docx)

    def test_07_all_11_reference_directories_exist(self):
        """Verify that all 11 required sample directories physically exist on disk."""
        expected_dirs = [
            PROJECT_ROOT / "samples" / "estimate" / "stores",
            PROJECT_ROOT / "samples" / "estimate" / "r_and_m",
            PROJECT_ROOT / "samples" / "quotation" / "stores" / "general",
            PROJECT_ROOT / "samples" / "quotation" / "stores" / "battery",
            PROJECT_ROOT / "samples" / "quotation" / "stores" / "fuel",
            PROJECT_ROOT / "samples" / "quotation" / "stores" / "furniture",
            PROJECT_ROOT / "samples" / "quotation" / "r_and_m" / "vehicle",
            PROJECT_ROOT / "samples" / "quotation" / "r_and_m" / "heavy_vehicle",
            PROJECT_ROOT / "samples" / "quotation" / "r_and_m" / "powerhouse",
            PROJECT_ROOT / "samples" / "bazar_committee_order" / "stores",
            PROJECT_ROOT / "samples" / "bazar_committee_order" / "r_and_m",
        ]

        for d in expected_dirs:
            self.assertTrue(d.exists(), f"Sample directory missing: {d}")
            self.assertTrue(d.is_dir(), f"Expected directory but found file: {d}")


if __name__ == "__main__":
    unittest.main()
