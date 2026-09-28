"""
Unit tests for General Supply UI document generation integration.

Tests:
1. Category validation for document generation (Stores -> General only)
2. Incomplete input validation before document generation
3. UI generate_estimate invocation and status update
4. UI generate_quotations invocation and status update
5. UI generate_all_documents invocation and file creation
6. Overwrite confirmation handling (accept vs cancel)
"""

import tempfile
import unittest
from pathlib import Path
from decimal import Decimal
from unittest.mock import patch, MagicMock

import tkinter as tk

from src.ui.main_window import ProcurementEntryWindow
from src.core.draft_storage import load_draft


class TestGeneralSupplyUI(unittest.TestCase):
    """UI integration tests for General Supply document generation."""

    def setUp(self):
        self.patch_info = patch("tkinter.messagebox.showinfo")
        self.patch_error = patch("tkinter.messagebox.showerror")
        self.patch_warning = patch("tkinter.messagebox.showwarning")
        self.mock_info = self.patch_info.start()
        self.mock_error = self.patch_error.start()
        self.mock_warning = self.patch_warning.start()

        self.root = tk.Tk()
        self.root.withdraw()
        self.app = ProcurementEntryWindow(self.root)
        self.temp_dir = tempfile.TemporaryDirectory()
        self.test_output = Path(self.temp_dir.name)

    def tearDown(self):
        self.temp_dir.cleanup()
        self.root.destroy()
        self.patch_info.stop()
        self.patch_error.stop()
        self.patch_warning.stop()

    def test_category_guard_rejects_other_categories(self):
        self.app.var_type.set("Stationery")
        self.app.var_subtype.set("Official")
        record, errors = self.app.validate_for_generation()
        self.assertIsNone(record)
        self.assertTrue(any("Stores → General" in e for e in errors))

    def test_validation_rejects_incomplete_items(self):
        self.app.var_type.set("Stores")
        self.app.var_subtype.set("General")
        self.app.set_item_count(1)
        self.app.set_row_data(0, "", "1", "0")  # missing desc, zero rate

        record, errors = self.app.validate_for_generation()
        self.assertIsNone(record)
        self.assertTrue(len(errors) > 0)

    def test_ui_generate_estimate(self):
        seed_path = Path("D:/Quotation Preparation/data/drafts/general_supply_14_items.json")
        self.app.load_draft(file_path=str(seed_path))

        est_path = self.app.generate_estimate(output_dir=self.test_output, overwrite=True)
        self.assertIsNotNone(est_path)
        self.assertTrue(est_path.exists())
        self.assertIn("Estimate generated", self.app.var_status.get())

    def test_ui_generate_quotations(self):
        seed_path = Path("D:/Quotation Preparation/data/drafts/general_supply_14_items.json")
        self.app.load_draft(file_path=str(seed_path))

        docs = self.app.generate_quotations(output_dir=self.test_output, overwrite=True)
        self.assertIsNotNone(docs)
        self.assertTrue(docs["madina"].exists())
        self.assertTrue(docs["rumi"].exists())
        self.assertIn("Quotations generated", self.app.var_status.get())

    def test_ui_generate_all_documents(self):
        seed_path = Path("D:/Quotation Preparation/data/drafts/general_supply_14_items.json")
        self.app.load_draft(file_path=str(seed_path))

        docs = self.app.generate_all_documents(output_dir=self.test_output, overwrite=True)
        self.assertIsNotNone(docs)
        self.assertTrue(docs["estimate"].exists())
        self.assertTrue(docs["madina_quotation"].exists())
        self.assertTrue(docs["rumi_quotation"].exists())
        self.assertIn("All documents generated successfully", self.app.var_status.get())

    @patch("tkinter.messagebox.askyesno", return_value=False)
    def test_ui_generate_estimate_overwrite_declined(self, mock_ask):
        seed_path = Path("D:/Quotation Preparation/data/drafts/general_supply_14_items.json")
        self.app.load_draft(file_path=str(seed_path))

        # Create dummy file to simulate existing
        existing_file = self.test_output / "Estimate.docx"
        existing_file.write_text("dummy", encoding="utf-8")

        result = self.app.generate_estimate(output_dir=self.test_output, overwrite=None)
        self.assertIsNone(result)

    def test_ui_generate_estimate_produces_only_one_estimate_file(self):
        """Verify Stores estimate generation produces only Estimate.docx and no duplicate legacy files."""
        seed_path = Path("D:/Quotation Preparation/data/drafts/general_supply_14_items.json")
        self.app.load_draft(file_path=str(seed_path))

        est_path = self.app.generate_estimate(output_dir=self.test_output, overwrite=True)
        self.assertIsNotNone(est_path)
        self.assertEqual(est_path.name, "Estimate.docx")
        self.assertTrue(est_path.exists())

        # Assert no duplicate legacy estimate exists
        legacy_path = self.test_output / "Estimate_General_Supply.docx"
        self.assertFalse(legacy_path.exists())

        # Assert exactly one estimate file in the output directory
        est_files = list(self.test_output.glob("*Estimate*.docx"))
        self.assertEqual(len(est_files), 1)
        self.assertEqual(est_files[0].name, "Estimate.docx")
    def test_ui_generate_quotations_produces_only_three_quotation_files(self):
        """Verify Stores quotation generation produces strictly Quotation_1, 2, 3 and no duplicate files."""
        seed_path = Path("D:/Quotation Preparation/data/drafts/general_supply_14_items.json")
        self.app.load_draft(file_path=str(seed_path))

        docs = self.app.generate_quotations(output_dir=self.test_output, overwrite=True)
        self.assertIsNotNone(docs)
        self.assertTrue(docs["quotation_1"].exists())
        self.assertTrue(docs["quotation_2"].exists())
        self.assertTrue(docs["quotation_3"].exists())

        # Assert no duplicate legacy quotation files exist
        self.assertFalse((self.test_output / "Quotation_Madina.docx").exists())
        self.assertFalse((self.test_output / "Quotation_Rumi.docx").exists())

        # Assert exactly 3 files in the output directory
        q_files = sorted(f.name for f in self.test_output.glob("*.docx"))
        self.assertEqual(q_files, ["Quotation_1.docx", "Quotation_2.docx", "Quotation_3.docx"])

    def test_ui_generate_estimate_and_quotations(self):
        """Verify Generate Estimate & Quotations generates strictly 4 files with zero duplicates."""
        seed_path = Path("D:/Quotation Preparation/data/drafts/general_supply_14_items.json")
        self.app.load_draft(file_path=str(seed_path))

        docs = self.app.generate_estimate_and_quotations(output_dir=self.test_output, overwrite=True)
        self.assertIsNotNone(docs)
        self.assertTrue(docs["estimate"].exists())
        self.assertTrue(docs["quotation_1"].exists())
        self.assertTrue(docs["quotation_2"].exists())
        self.assertTrue(docs["quotation_3"].exists())

        # Assert exactly 4 files in output folder: Estimate and 3 quotations
        out_files = sorted(f.name for f in self.test_output.glob("*.docx"))
        expected_files = ["Estimate.docx", "Quotation_1.docx", "Quotation_2.docx", "Quotation_3.docx"]
        self.assertEqual(out_files, expected_files)
        self.assertIn("Estimate and Quotations generated", self.app.var_status.get())


    @patch("src.ui.main_window.find_template_file", return_value=None)
    def test_ui_generate_bazar_committee_order_notifies_missing_template(self, mock_find):
        """Verify Bazar Committee Order cleanly notifies user when template is not yet placed."""
        seed_path = Path("D:/Quotation Preparation/data/drafts/general_supply_14_items.json")
        self.app.load_draft(file_path=str(seed_path))

        res = self.app.generate_bazar_committee_order(output_dir=self.test_output, overwrite=True)
        self.assertIsNone(res)
        self.mock_info.assert_called()
        self.assertIn("Bazar Committee Order template pending", self.app.var_status.get())

    @patch("os.startfile")
    def test_ui_open_output_folder(self, mock_startfile):
        """Verify Open Output Folder resolves title directory and invokes startfile."""
        self.app.var_title.set("Procurement 2026 Test")
        self.app.open_output_folder()
        mock_startfile.assert_called_once()
        called_path = str(mock_startfile.call_args[0][0])
        self.assertIn("Procurement 2026 Test", called_path)

    def test_ui_personnel_dropdowns_and_estimate_generation(self):
        """Verify selecting personnel via UI dropdowns updates generated Estimate document."""
        import docx
        seed_path = Path("D:/Quotation Preparation/data/drafts/general_supply_14_items.json")
        self.app.load_draft(file_path=str(seed_path))

        # Check default UI selections
        self.assertEqual(self.app.var_pers_sec.get(), "Md. Arkiarem Chowdhury Emon")
        self.assertEqual(self.app.var_pers_chair.get(), "Md. Koysul Bari")
        self.assertEqual(self.app.var_pers_approved.get(), "Mahmud Hasan")

        # Change dropdown selections
        self.app.var_pers_sec.set("Tareque Ahmed")
        self.app.var_pers_m1.set("Md. Arkiarem Chowdhury Emon")

        # Generate estimate
        est_path = self.app.generate_estimate(output_dir=self.test_output, overwrite=True)
        self.assertIsNotNone(est_path)
        self.assertTrue(est_path.exists())

        # Inspect generated DOCX
        doc = docx.Document(str(est_path))
        t1 = doc.tables[1]
        # Col 0 (Member Sec) should now have Tareque Ahmed
        self.assertIn("(Tareque Ahmed)", t1.rows[1].cells[0].text)
        self.assertIn("& Member Secretary", t1.rows[1].cells[0].text)
        # Col 1 (Member 1) should now have Md. Arkiarem Chowdhury Emon
        self.assertIn("(Md. Arkiarem Chowdhury Emon)", t1.rows[1].cells[1].text)
        self.assertIn("& Member", t1.rows[1].cells[1].text)

    def test_ui_generate_csv_stores(self):
        """Verify UI Generate CSV produces both e-GP CSVs for Stores."""
        seed_path = Path("D:/Quotation Preparation/data/drafts/general_supply_14_items.json")
        self.app.load_draft(file_path=str(seed_path))

        csv_res = self.app.generate_csv(output_dir=self.test_output, overwrite=True)
        self.assertIsNotNone(csv_res)
        self.assertIn("tech_spec", csv_res)
        self.assertIn("price_schedule", csv_res)
        self.assertTrue(csv_res["tech_spec"].exists())
        self.assertTrue(csv_res["price_schedule"].exists())
        self.assertIn("CSV file(s) generated successfully", self.app.var_status.get())

    def test_ui_generate_all_includes_bazar_and_csv(self):
        """Verify Generate All in UI produces Estimate, 3 Quotations, Bazar Order, and CSVs."""
        seed_path = Path("D:/Quotation Preparation/data/drafts/general_supply_14_items.json")
        self.app.load_draft(file_path=str(seed_path))

        results = self.app.generate_all_documents(output_dir=self.test_output, overwrite=True)
        self.assertIsNotNone(results)
        self.assertIn("estimate", results)
        self.assertIn("quotation_1", results)
        self.assertIn("quotation_2", results)
        self.assertIn("quotation_3", results)
        self.assertIn("bazar_committee_order", results)
        self.assertIn("tech_spec", results)
        self.assertIn("price_schedule", results)

        for doc_key, doc_path in results.items():
            self.assertTrue(doc_path.exists(), f"File for {doc_key} does not exist at {doc_path}")

        # Assert all files are directly inside the flat output folder (no nested subdirectories)
        self.assertEqual(results["bazar_committee_order"], self.test_output / "Bazar_Committee_Order.docx")
        subdirs = [p for p in self.test_output.iterdir() if p.is_dir()]
        self.assertEqual(subdirs, [], f"Unexpected subdirectories created: {subdirs}")

    def test_ui_generate_all_repeated_runs_no_duplicates_or_subdirs(self):
        """Verify repeated calls to generate_all_documents overwrite cleanly without duplicate files or nested dirs."""
        seed_path = Path("D:/Quotation Preparation/data/drafts/general_supply_14_items.json")
        self.app.load_draft(file_path=str(seed_path))

        # First run
        res1 = self.app.generate_all_documents(output_dir=self.test_output, overwrite=True)
        self.assertIsNotNone(res1)
        files_run1 = sorted([p.name for p in self.test_output.iterdir() if p.is_file()])

        # Second run (immediate repeat)
        res2 = self.app.generate_all_documents(output_dir=self.test_output, overwrite=True)
        self.assertIsNotNone(res2)
        files_run2 = sorted([p.name for p in self.test_output.iterdir() if p.is_file()])

        expected_files = sorted([
            "Estimate.docx",
            "Quotation_1.docx",
            "Quotation_2.docx",
            "Quotation_3.docx",
            "Bazar_Committee_Order.docx",
            "eGP_Technical_Specification.csv",
            "eGP_Price_Schedule_of_Goods.csv",
        ])
        self.assertEqual(files_run1, expected_files)
        self.assertEqual(files_run2, expected_files)

        # Confirm zero subdirectories created across repeat generations
        subdirs = [p for p in self.test_output.iterdir() if p.is_dir()]
        self.assertEqual(subdirs, [], f"Unexpected subdirectories on repeat run: {subdirs}")

    def test_ui_bazar_committee_dropdowns_and_generation(self):
        """Verify UI dropdown selection for Bazar Committee members (in Bangla) updates generated document."""
        import docx
        seed_path = Path("D:/Quotation Preparation/data/drafts/general_supply_14_items.json")
        self.app.load_draft(file_path=str(seed_path))

        # Check default UI selections in Bangla
        self.assertEqual(self.app.var_bazar_convener.get(), "জনাব মোঃ কায়সুল বারী")
        self.assertEqual(self.app.var_bazar_m1.get(), "জনাব মোঃ রেজাউল করিম")
        self.assertEqual(self.app.var_bazar_m2.get(), "জনাব মোঃ কামরুল হাসান")
        self.assertEqual(self.app.var_bazar_sec.get(), "জনাব মোঃ আরকিয়ারেম চৌধুরী ইমন")

        # Change dropdown selections to other committee members in Bangla
        self.app.var_bazar_m1.set("জনাব তারেক আহমেদ")
        self.app.var_bazar_m2.set("জনাব অভিজিৎ চন্দ্র পাল")
        self.app.var_bazar_sec.set("জনাব গাজী মোঃ এনায়েত উল্লাহ")

        # Build personnel
        bp = self.app.build_bazar_committee_personnel()
        self.assertEqual(bp.president.name_en, "Md. Koysul Bari")
        self.assertEqual(bp.member_1.name_en, "Tareque Ahmed")
        self.assertEqual(bp.member_2.name_en, "Abhijit Chandra Paul")
        self.assertEqual(bp.member_secretary.name_en, "Gazi Md. Enayet Ullah")

        # Generate Bazar Committee Order
        order_path = self.app.generate_bazar_committee_order(output_dir=self.test_output, overwrite=True)
        self.assertIsNotNone(order_path)
        self.assertTrue(order_path.exists())

        # Inspect generated DOCX
        doc = docx.Document(str(order_path))
        t0 = doc.tables[0]
        # Row 2 (Member 1) should now have Tareque Ahmed
        self.assertIn("জনাব তারেক আহমেদ", t0.rows[2].cells[1].text)
        # Row 3 (Member 2) should now have Abhijit Chandra Paul
        self.assertIn("জনাব অভিজিৎ চন্দ্র পাল", t0.rows[3].cells[1].text)
        # Row 4 (Member Sec) should now have Gazi Md. Enayet Ullah
        self.assertIn("জনাব গাজী মোঃ এনায়েত উল্লাহ", t0.rows[4].cells[1].text)


if __name__ == "__main__":
    unittest.main()
