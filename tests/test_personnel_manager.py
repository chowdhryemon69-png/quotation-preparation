"""
Unit tests for Central Personnel Manager.
Tests:
1. Loading central personnel list.
2. Lookup by English name.
3. Adding and updating personnel records.
4. Constructing default estimate personnel.
5. Persistence to JSON and schema validation.
"""

import tempfile
import unittest
from pathlib import Path

from src.core.models import PersonnelMember, EstimatePersonnel
from src.core.personnel_manager import (
    load_personnel_list,
    save_personnel_list,
    get_all_personnel,
    get_personnel_names,
    get_personnel_by_name,
    add_or_update_personnel,
    get_default_estimate_personnel,
)


class TestPersonnelManager(unittest.TestCase):
    """Test suite for central personnel management."""

    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.test_file = Path(self.temp_dir.name) / "test_personnel.json"

    def tearDown(self):
        self.temp_dir.cleanup()

    def test_01_load_default_personnel(self):
        """Verify default personnel list contains the 7 official BPDB personnel."""
        personnel = load_personnel_list(self.test_file)
        self.assertGreaterEqual(len(personnel), 7)

        names = get_personnel_names(self.test_file)
        self.assertIn("Md. Arkiarem Chowdhury Emon", names)
        self.assertIn("Md. Koysul Bari", names)
        self.assertIn("Mahmud Hasan", names)

    def test_02_get_personnel_by_name(self):
        """Verify finding personnel by name is case-insensitive."""
        p = get_personnel_by_name("md. arkiarem chowdhury emon", self.test_file)
        self.assertIsNotNone(p)
        self.assertEqual(p.employee_id, "1-02704")
        self.assertEqual(p.designation_en, "Assistant Engineer")
        self.assertEqual(p.name_bn, "মোঃ আরকিয়ারেম চৌধুরী ইমন")

        missing = get_personnel_by_name("Non Existent Person", self.test_file)
        self.assertIsNone(missing)

    def test_03_add_and_update_personnel(self):
        """Verify adding and updating personnel records."""
        new_person = PersonnelMember(
            name_en="Engr. Test User",
            name_bn="টেস্ট ইউজার",
            designation_en="Sub-Divisional Engineer",
            department="MMD-1",
            office="KHS, BPDB, Kaptai",
            employee_id="1-77777",
        )
        add_or_update_personnel(new_person, self.test_file)

        retrieved = get_personnel_by_name("Engr. Test User", self.test_file)
        self.assertIsNotNone(retrieved)
        self.assertEqual(retrieved.employee_id, "1-77777")
        self.assertEqual(retrieved.name_bn, "টেস্ট ইউজার")

        # Update
        updated_person = PersonnelMember(
            name_en="Engr. Test User",
            name_bn="টেস্ট ইউজার (আপডেট)",
            designation_en="Executive Engineer",
            department="MMD-1",
            office="KHS, BPDB, Kaptai",
            employee_id="1-77777",
        )
        add_or_update_personnel(updated_person, self.test_file)
        retrieved2 = get_personnel_by_name("Engr. Test User", self.test_file)
        self.assertEqual(retrieved2.designation_en, "Executive Engineer")
        self.assertEqual(retrieved2.name_bn, "টেস্ট ইউজার (আপডেট)")

    def test_04_get_default_estimate_personnel(self):
        """Verify default estimate personnel contains all 4 committee positions and 3 approval positions."""
        est_pers = get_default_estimate_personnel(self.test_file)
        self.assertIsNotNone(est_pers.member_secretary)
        self.assertEqual(est_pers.member_secretary.name_en, "Md. Arkiarem Chowdhury Emon")

        self.assertIsNotNone(est_pers.member_1)
        self.assertEqual(est_pers.member_1.name_en, "Tareque Ahmed")

        self.assertIsNotNone(est_pers.member_2)
        self.assertEqual(est_pers.member_2.name_en, "Abhijit Chandra Paul")

        self.assertIsNotNone(est_pers.chairperson)
        self.assertEqual(est_pers.chairperson.name_en, "Md. Koysul Bari")

        self.assertIsNotNone(est_pers.proposed_by)
        self.assertEqual(est_pers.proposed_by.name_en, "Md. Arkiarem Chowdhury Emon")

        self.assertIsNotNone(est_pers.certified_by)
        self.assertEqual(est_pers.certified_by.name_en, "Md. Koysul Bari")

        self.assertIsNotNone(est_pers.approved_by)
        self.assertEqual(est_pers.approved_by.name_en, "Mahmud Hasan")


if __name__ == "__main__":
    unittest.main()
