"""
Unit tests for Bilingual Personnel Models (Estimate and Bazar Committee Order).

Tests:
1. PersonnelMember model validation with English and Bangla fields.
2. EstimatePersonnel model with prepared_by, checked_by, approved_by, and member list.
3. BazarCommitteePersonnel model with president, member_secretary, ordering_authority, and member list.
4. Separate structures for Estimate vs. Bazar Committee Order.
5. Attachment to ProcurementRecord.
6. Persistence through draft save and load cycles.
7. Backward compatibility for legacy drafts without personnel fields.
"""

import tempfile
import unittest
from pathlib import Path
from decimal import Decimal

from src.core.models import (
    PersonnelMember,
    EstimatePersonnel,
    BazarCommitteePersonnel,
    ProcurementItem,
    ProcurementRecord,
)
from src.core.draft_storage import save_draft, load_draft


class TestPersonnelModels(unittest.TestCase):
    """Test suite for bilingual personnel structures."""

    def test_01_personnel_member_bilingual(self):
        """Verify PersonnelMember holds English and Bangla credentials."""
        member = PersonnelMember(
            name_en="Md. Rafiqul Islam",
            designation_en="Sub-Assistant Engineer",
            name_bn="মোঃ রফিকুল ইসলাম",
            designation_bn="উপ-সহকারী প্রকৌশলী",
            department="Electrical",
            office="Main Station",
            role="Prepared By",
        )
        self.assertEqual(member.name_en, "Md. Rafiqul Islam")
        self.assertEqual(member.designation_en, "Sub-Assistant Engineer")
        self.assertEqual(member.name_bn, "মোঃ রফিকুল ইসলাম")
        self.assertEqual(member.designation_bn, "উপ-সহকারী প্রকৌশলী")
        self.assertEqual(member.role, "Prepared By")

    def test_02_estimate_personnel_structure(self):
        """Verify EstimatePersonnel configuration with 3 key signatories."""
        prep = PersonnelMember(
            name_en="Engr. A",
            designation_en="Sub-Assistant Engineer",
            role="Prepared By",
        )
        check = PersonnelMember(
            name_en="Engr. B",
            designation_en="Assistant Engineer",
            role="Checked By",
        )
        appr = PersonnelMember(
            name_en="Engr. C",
            designation_en="Executive Engineer",
            role="Approved By",
        )
        est_personnel = EstimatePersonnel(
            prepared_by=prep,
            checked_by=check,
            approved_by=appr,
            members=[prep, check, appr],
        )

        self.assertEqual(est_personnel.prepared_by.name_en, "Engr. A")
        self.assertEqual(est_personnel.checked_by.name_en, "Engr. B")
        self.assertEqual(est_personnel.approved_by.name_en, "Engr. C")
        self.assertEqual(len(est_personnel.members), 3)

    def test_03_bazar_committee_personnel_structure(self):
        """Verify BazarCommitteePersonnel with Convener, Member Secretary, Members, and Ordering Authority."""
        convener = PersonnelMember(
            name_en="Mr. X",
            designation_en="Senior Officer",
            role="Convener",
        )
        sec = PersonnelMember(
            name_en="Mr. Y",
            designation_en="Assistant Director",
            role="Member Secretary",
        )
        auth = PersonnelMember(
            name_en="Mr. Z",
            designation_en="Director General",
            role="Ordering Authority",
        )
        member1 = PersonnelMember(
            name_en="Mr. M1",
            designation_en="Officer",
            role="Member",
        )

        bazar_personnel = BazarCommitteePersonnel(
            president=convener,
            member_secretary=sec,
            ordering_authority=auth,
            members=[convener, sec, member1],
        )

        self.assertEqual(bazar_personnel.president.name_en, "Mr. X")
        self.assertEqual(bazar_personnel.member_secretary.name_en, "Mr. Y")
        self.assertEqual(bazar_personnel.ordering_authority.name_en, "Mr. Z")
        self.assertEqual(len(bazar_personnel.members), 3)

    def test_04_procurement_record_personnel_integration(self):
        """Verify ProcurementRecord can hold both separate personnel objects."""
        est_pers = EstimatePersonnel(
            prepared_by=PersonnelMember(name_en="Estimator 1"),
        )
        bazar_pers = BazarCommitteePersonnel(
            president=PersonnelMember(name_en="Convener 1"),
        )
        item = ProcurementItem(
            serial_no=1,
            description="Paper A4",
            quantity=Decimal("10"),
            unit="Rim",
            base_rate=Decimal("450"),
        )
        record = ProcurementRecord(
            date="2026-09-25",
            title="Office Supply 2026",
            procurement_type="Stores",
            procurement_subtype="General",
            items=[item],
            estimate_personnel=est_pers,
            bazar_committee_personnel=bazar_pers,
        )

        self.assertIsNotNone(record.estimate_personnel)
        self.assertIsNotNone(record.bazar_committee_personnel)
        self.assertEqual(record.estimate_personnel.prepared_by.name_en, "Estimator 1")
        self.assertEqual(record.bazar_committee_personnel.president.name_en, "Convener 1")

    def test_05_draft_storage_preserves_personnel(self):
        """Verify saving and loading drafts round-trips both personnel configurations."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            draft_file = Path(tmp_dir) / "test_personnel_draft.json"

            prep = PersonnelMember(
                name_en="Md. Rahim",
                name_bn="মোঃ রহিম",
                designation_en="SAE",
                designation_bn="এসএই",
            )
            pres = PersonnelMember(
                name_en="Dr. Karim",
                name_bn="ডঃ করিম",
                designation_en="Convener",
                designation_bn="আহ্বায়ক",
            )
            item = ProcurementItem(
                serial_no=1,
                description="Paint",
                quantity=Decimal("5"),
                unit="Gallon",
                base_rate=Decimal("1200"),
            )
            record = ProcurementRecord(
                date="2026-09-25",
                title="Paints Draft",
                procurement_type="Stores",
                procurement_subtype="General",
                items=[item],
                estimate_personnel=EstimatePersonnel(prepared_by=prep),
                bazar_committee_personnel=BazarCommitteePersonnel(president=pres),
            )

            # Save draft
            save_draft(record, draft_file)
            self.assertTrue(draft_file.exists())

            # Load draft
            loaded = load_draft(draft_file)
            self.assertEqual(loaded.title, "Paints Draft")
            self.assertIsNotNone(loaded.estimate_personnel)
            self.assertEqual(loaded.estimate_personnel.prepared_by.name_en, "Md. Rahim")
            self.assertEqual(loaded.estimate_personnel.prepared_by.name_bn, "মোঃ রহিম")
            self.assertIsNotNone(loaded.bazar_committee_personnel)
            self.assertEqual(loaded.bazar_committee_personnel.president.name_en, "Dr. Karim")
            self.assertEqual(loaded.bazar_committee_personnel.president.name_bn, "ডঃ করিম")

    def test_06_legacy_draft_compatibility(self):
        """Verify drafts without personnel fields load safely with None."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            draft_file = Path(tmp_dir) / "legacy_draft.json"

            item = ProcurementItem(
                serial_no=1,
                description="Toner",
                quantity=Decimal("2"),
                unit="Nos",
                base_rate=Decimal("3500"),
            )
            record = ProcurementRecord(
                date="2026-09-25",
                title="Legacy Draft",
                procurement_type="Stores",
                procurement_subtype="General",
                items=[item],
            )

            save_draft(record, draft_file)
            loaded = load_draft(draft_file)
            self.assertEqual(loaded.title, "Legacy Draft")
            self.assertIsNone(loaded.estimate_personnel)
            self.assertIsNone(loaded.bazar_committee_personnel)


if __name__ == "__main__":
    unittest.main()
