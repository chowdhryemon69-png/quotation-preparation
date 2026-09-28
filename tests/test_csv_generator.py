"""
Comprehensive Test Suite for e-GP CSV Generation and Full Procurement Package.

Verifies:
1. Stores CSVs:
   - eGP_Technical_Specification.csv
   - eGP_Price_Schedule_of_Goods.csv
   - Correct rows and data transfer from Estimate.
   - ABSENCE of Unit Rate, Cost/Total, VAT, AIT/tax, Profit, Overhead, Grand Total.
   - Quotation rates are NEVER used.
2. R&M CSV:
   - eGP_BOQ.csv
   - Correct data transfer from Estimate.
   - ABSENCE of pricing, rates, VAT, AIT, profit, overhead.
3. Complete Stores Package:
   - Estimate.docx
   - Quotation_1.docx
   - Quotation_2.docx
   - Quotation_3.docx
   - Bazar_Committee_Order.docx
   - eGP_Technical_Specification.csv
   - eGP_Price_Schedule_of_Goods.csv
4. Complete R&M Package:
   - Estimate.docx
   - Quotation_1.docx
   - Quotation_2.docx
   - Quotation_3.docx
   - Bazar_Committee_Order.docx
   - eGP_BOQ.csv
"""

import csv
import json
import shutil
from pathlib import Path
from decimal import Decimal
import unittest

from src.core.models import ProcurementItem, ProcurementRecord
from src.core.calculator import calculate_estimate
from src.core.csv_generator import (
    generate_csv_files,
    generate_tech_spec_csv,
    generate_price_schedule_csv,
    generate_boq_csv,
    EGP_TECH_SPEC_HEADERS,
    EGP_PRICE_SCHEDULE_HEADERS,
    EGP_BOQ_HEADERS,
    EGP_TECH_SPEC_FILENAME,
    EGP_PRICE_SCHEDULE_FILENAME,
    EGP_BOQ_FILENAME,
)
from src.generators.stores_estimate_generator import StoresEstimateGenerator
from src.generators.stores_general_quotation_generator import StoresGeneralQuotationGenerator
from src.generators.bazar_committee_order_generator import BazarCommitteeOrderGenerator
from src.core.output_manager import (
    get_estimate_output_path,
    get_bazar_committee_order_output_path,
)


class TestEgpCsvGenerator(unittest.TestCase):
    """Unit tests for e-GP CSV generation."""

    def setUp(self):
        self.test_dir = Path("D:/Quotation Preparation/output/test_csv_pkg")
        self.test_dir.mkdir(parents=True, exist_ok=True)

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
        self.stores_record = ProcurementRecord(
            date=seed["date"],
            title=seed["title"],
            procurement_type="Stores",
            procurement_subtype="General",
            items=self.items,
        )
        self.rm_record = ProcurementRecord(
            date="2026-09-24",
            title='Repair and Maintenance of Vehicle No 123',
            procurement_type="R&M",
            procurement_subtype="General",
            items=self.items[:5],
        )

    def tearDown(self):
        if self.test_dir.exists():
            shutil.rmtree(self.test_dir)

    def test_stores_csv_generation(self):
        """Test Stores produces Technical Specification and Price Schedule CSVs."""
        res = generate_csv_files(self.stores_record, self.test_dir)
        self.assertIn("tech_spec", res)
        self.assertIn("price_schedule", res)

        tech_file = res["tech_spec"]
        price_file = res["price_schedule"]

        self.assertTrue(tech_file.exists())
        self.assertTrue(price_file.exists())
        self.assertEqual(tech_file.name, EGP_TECH_SPEC_FILENAME)
        self.assertEqual(price_file.name, EGP_PRICE_SCHEDULE_FILENAME)

        # Inspect Technical Specification CSV
        with open(tech_file, mode="r", encoding="utf-8-sig") as f:
            reader = list(csv.reader(f))
            self.assertEqual(reader[0], EGP_TECH_SPEC_HEADERS)
            self.assertEqual(len(reader) - 1, len(self.items))  # 14 rows

            for idx, item in enumerate(self.items):
                row = reader[idx + 1]
                self.assertEqual(row[0], str(item.serial_no))
                self.assertEqual(row[1], item.description.strip())
                self.assertEqual(row[2], (item.specification or "").strip())
                self.assertEqual(row[3], "Visual")

        # Inspect Price Schedule CSV
        with open(price_file, mode="r", encoding="utf-8-sig") as f:
            reader = list(csv.reader(f))
            self.assertEqual(reader[0], EGP_PRICE_SCHEDULE_HEADERS)
            self.assertEqual(len(reader) - 1, len(self.items))

            for idx, item in enumerate(self.items):
                row = reader[idx + 1]
                self.assertEqual(row[0], str(item.serial_no))
                expected_desc = (
                    f"{item.description.strip()}({item.specification.strip()})"
                    if item.specification and item.specification.strip()
                    else item.description.strip()
                )
                self.assertEqual(row[1], expected_desc)
                self.assertEqual(row[2], item.unit.strip())
                # Format check
                self.assertNotIn("BDT", row[3])
                self.assertNotIn(",", row[3])
                self.assertEqual(row[4], "PM Ware House, KHS, BPDB, Kaptai")
                self.assertEqual(row[5], "25")

    def test_forbidden_pricing_elements_in_stores_csv(self):
        """Verify strict absence of rates, totals, VAT, AIT, profit, overhead, quotation pricing."""
        res = generate_csv_files(self.stores_record, self.test_dir)
        tech_text = res["tech_spec"].read_text(encoding="utf-8-sig")
        price_text = res["price_schedule"].read_text(encoding="utf-8-sig")

        forbidden_words = [
            "rate", "cost", "vat", "ait", "tax", "profit", "overhead",
            "establishment", "grand total", "total", "quotation", "price",
        ]

        # Check Tech Spec headers & content
        for word in forbidden_words:
            self.assertNotIn(word, tech_text.lower())

        # Price schedule header contains "price schedule" in filename but NOT in column data
        with open(res["price_schedule"], mode="r", encoding="utf-8-sig") as f:
            reader = list(csv.reader(f))
            for h in reader[0]:
                self.assertNotIn("rate", h.lower())
                self.assertNotIn("cost", h.lower())
                self.assertNotIn("vat", h.lower())
                self.assertNotIn("ait", h.lower())
                self.assertNotIn("profit", h.lower())
                self.assertNotIn("overhead", h.lower())
                self.assertNotIn("total", h.lower())

    def test_rm_boq_csv_generation(self):
        """Test R&M produces exactly eGP_BOQ.csv with no pricing elements."""
        res = generate_csv_files(self.rm_record, self.test_dir)
        self.assertIn("boq", res)
        self.assertNotIn("tech_spec", res)
        self.assertNotIn("price_schedule", res)

        boq_file = res["boq"]
        self.assertTrue(boq_file.exists())
        self.assertEqual(boq_file.name, EGP_BOQ_FILENAME)

        with open(boq_file, mode="r", encoding="utf-8-sig") as f:
            reader = list(csv.reader(f))
            self.assertEqual(reader[0], EGP_BOQ_HEADERS)
            self.assertEqual(len(reader) - 1, 5)

            for idx, item in enumerate(self.rm_record.items):
                row = reader[idx + 1]
                self.assertEqual(row[0], str(item.serial_no))
                self.assertEqual(row[1], item.description.strip())
                self.assertEqual(row[2], (item.specification or "").strip())
                self.assertEqual(row[3], item.unit.strip())

        # Absence of pricing in BOQ CSV
        boq_text = boq_file.read_text(encoding="utf-8-sig")
        for word in ["rate", "cost", "vat", "ait", "tax", "profit", "overhead", "grand total"]:
            self.assertNotIn(word, boq_text.lower())


class TestProcurementPackageGeneration(unittest.TestCase):
    """Test full procurement packages for Stores and R&M."""

    def setUp(self):
        self.test_dir = Path("D:/Quotation Preparation/output/test_full_package")
        self.test_dir.mkdir(parents=True, exist_ok=True)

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
        self.stores_record = ProcurementRecord(
            date=seed["date"],
            title=seed["title"],
            procurement_type="Stores",
            procurement_subtype="General",
            items=self.items,
        )

    def tearDown(self):
        if self.test_dir.exists():
            shutil.rmtree(self.test_dir)

    def test_stores_complete_package(self):
        """
        Verify complete Stores package generation produces exactly:
        - Estimate.docx
        - Quotation_1.docx
        - Quotation_2.docx
        - Quotation_3.docx
        - Bazar_Committee_Order.docx
        - eGP_Technical_Specification.csv
        - eGP_Price_Schedule_of_Goods.csv
        """
        out_dir = self.test_dir / "stores_pkg"
        out_dir.mkdir(parents=True, exist_ok=True)

        # 1. Estimate
        summary = calculate_estimate(self.stores_record.items)
        est_path = out_dir / "Estimate.docx"
        StoresEstimateGenerator.generate(self.stores_record, summary, est_path)

        # 2. Quotations
        StoresGeneralQuotationGenerator.generate_all(self.stores_record, out_dir)

        # 3. Bazar Committee Order
        bazar_path = out_dir / "Bazar_Committee_Order.docx"
        BazarCommitteeOrderGenerator.generate(self.stores_record, bazar_path)

        # 4. CSVs
        generate_csv_files(self.stores_record, out_dir)

        # Inspect generated files
        all_files = sorted(f.name for f in out_dir.iterdir() if f.is_file())
        expected_files = sorted([
            "Estimate.docx",
            "Quotation_1.docx",
            "Quotation_2.docx",
            "Quotation_3.docx",
            "Bazar_Committee_Order.docx",
            "eGP_Technical_Specification.csv",
            "eGP_Price_Schedule_of_Goods.csv",
        ])

        self.assertEqual(all_files, expected_files)
        self.assertEqual(len(all_files), 7)

    def test_rm_complete_package(self):
        """
        Verify complete R&M package generation produces exactly:
        - Estimate.docx
        - Quotation_1.docx
        - Quotation_2.docx
        - Quotation_3.docx
        - Bazar_Committee_Order.docx
        - eGP_BOQ.csv
        """
        out_dir = self.test_dir / "rm_pkg"
        out_dir.mkdir(parents=True, exist_ok=True)

        rm_record = ProcurementRecord(
            date="2026-09-24",
            title='Repair and Maintenance of Vehicle No 123',
            procurement_type="R&M",
            procurement_subtype="General",
            items=self.items[:3],
        )

        # 1. Estimate
        summary = calculate_estimate(rm_record.items)
        est_path = out_dir / "Estimate.docx"
        StoresEstimateGenerator.generate(rm_record, summary, est_path)

        # 2. Quotations
        StoresGeneralQuotationGenerator.generate_all(rm_record, out_dir)

        # 3. Bazar Committee Order
        bazar_path = out_dir / "Bazar_Committee_Order.docx"
        BazarCommitteeOrderGenerator.generate(rm_record, bazar_path)

        # 4. CSV
        generate_csv_files(rm_record, out_dir)

        # Inspect generated files
        all_files = sorted(f.name for f in out_dir.iterdir() if f.is_file())
        expected_files = sorted([
            "Estimate.docx",
            "Quotation_1.docx",
            "Quotation_2.docx",
            "Quotation_3.docx",
            "Bazar_Committee_Order.docx",
            "eGP_BOQ.csv",
        ])

        self.assertEqual(all_files, expected_files)
        self.assertEqual(len(all_files), 6)


if __name__ == "__main__":
    unittest.main()
