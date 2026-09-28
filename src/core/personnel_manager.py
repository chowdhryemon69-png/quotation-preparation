"""
Central Personnel Management Module.

Provides:
1. Centralized personnel store with local persistence (data/personnel.json).
2. Bilingual personnel records (Name En/Bn, Designation En/Bn, Department, Office, Role, BPDB ID).
3. Pre-populated defaults based on the official BPDB Karnafuli Hydro Power Station reference samples.
4. Lookup by name for UI dropdown binding.
5. Extensible architecture allowing personnel to be added, edited, and queried.
"""

import json
from pathlib import Path
from typing import List, Optional, Dict, Any

from src.core.models import PersonnelMember, EstimatePersonnel, BazarCommitteePersonnel


DATA_DIR = Path("D:/Quotation Preparation/data")
PERSONNEL_FILE = DATA_DIR / "personnel.json"


DEFAULT_PERSONNEL: List[Dict[str, Any]] = [
    {
        "name_en": "Md. Koysul Bari",
        "name_bn": "মোঃ কায়সুল বারী",
        "designation_en": "Executive Engineer",
        "designation_bn": "নির্বাহী প্রকৌশলী",
        "department": "MMD-1",
        "office": "KHS, BPDB, Kaptai",
        "role": "Chairperson",
        "employee_id": "1-01948",
    },
    {
        "name_en": "Md. Rezaul Karim",
        "name_bn": "মোঃ রেজাউল করিম",
        "designation_en": "Assistant Engineer",
        "designation_bn": "সহকারী প্রকৌশলী",
        "department": "EMD-2",
        "office": "KHS, BPDB, Kaptai",
        "role": "Member",
        "employee_id": "1-02579",
    },
    {
        "name_en": "Md. Kamrul Hasan",
        "name_bn": "মোঃ কামরুল হাসান",
        "designation_en": "Assistant Engineer",
        "designation_bn": "সহকারী প্রকৌশলী",
        "department": "EMD-1",
        "office": "KHS, BPDB, Kaptai",
        "role": "Member",
        "employee_id": "1-02678",
    },
    {
        "name_en": "Md. Arkiarem Chowdhury Emon",
        "name_bn": "মোঃ আরকিয়ারেম চৌধুরী ইমন",
        "designation_en": "Assistant Engineer",
        "designation_bn": "সহকারী প্রকৌশলী",
        "department": "MMD-1",
        "office": "KHS, BPDB, Kaptai",
        "role": "Member Secretary",
        "employee_id": "1-02704",
    },
    {
        "name_en": "Tareque Ahmed",
        "name_bn": "তারেক আহমেদ",
        "designation_en": "Assistant Engineer",
        "designation_bn": "সহকারী প্রকৌশলী",
        "department": "MMD-2",
        "office": "KHS, BPDB, Kaptai",
        "role": "Member",
        "employee_id": "1-02654",
    },
    {
        "name_en": "Abhijit Chandra Paul",
        "name_bn": "অভিজিৎ চন্দ্র পাল",
        "designation_en": "Sub-Divisional Engineer",
        "designation_bn": "উপ-বিভাগীয় প্রকৌশলী",
        "department": "EMD-2",
        "office": "KHS, BPDB, Kaptai",
        "role": "Member",
        "employee_id": "01-02283",
    },
    {
        "name_en": "Gazi Md. Enayet Ullah",
        "name_bn": "গাজী মোঃ এনায়েত উল্লাহ",
        "designation_en": "Assistant Director",
        "designation_bn": "সহকারী পরিচালক (হিসাব)",
        "department": "Regional Accounts Office",
        "office": "BPDB, Kaptai",
        "role": "Member",
        "employee_id": "33-0331",
    },
    {
        "name_en": "Mohammed Ahsan Habib Chowdhury",
        "name_bn": "মোহাম্মদ আহসান হাবীব চৌধুরী",
        "designation_en": "Assistant Engineer",
        "designation_bn": "সহকারী প্রকৌশলী",
        "department": "EMD-1",
        "office": "KHS, BPDB, Kaptai",
        "role": "Member",
        "employee_id": "01-02451",
    },
    {
        "name_en": "Mahmud Hasan",
        "name_bn": "মাহমুদ হাসান",
        "designation_en": "Manager (SE)",
        "designation_bn": "ব্যবস্থাপক (তত্ত্বাবধায়ক প্রকৌশলী)",
        "department": "KHS",
        "office": "KHS, BPDB, Kaptai",
        "role": "Approved by",
        "employee_id": "01-1421",
    },
]

# Official 8-member committee roster in Bengali as provided in reference document
BAZAR_COMMITTEE_MEMBERS_BN: List[str] = [
    "জনাব মোঃ কায়সুল বারী",
    "জনাব মোঃ রেজাউল করিম",
    "জনাব মোঃ কামরুল হাসান",
    "জনাব মোঃ আরকিয়ারেম চৌধুরী ইমন",
    "জনাব তারেক আহমেদ",
    "জনাব অভিজিৎ চন্দ্র পাল",
    "জনাব গাজী মোঃ এনায়েত উল্লাহ",
    "জনাব মোহাম্মদ আহসান হাবীব চৌধুরী",
]


def get_bazar_personnel_names_bn() -> List[str]:
    """Get list of Bangla names for Bazar Committee UI dropdown options."""
    return list(BAZAR_COMMITTEE_MEMBERS_BN)


def ensure_personnel_file(file_path: Optional[Path] = None) -> Path:
    """Ensure data directory and personnel.json exist, initializing with defaults if missing."""
    target = file_path or PERSONNEL_FILE
    target.parent.mkdir(parents=True, exist_ok=True)
    if not target.exists():
        with open(target, "w", encoding="utf-8") as f:
            json.dump(DEFAULT_PERSONNEL, f, indent=2, ensure_ascii=False)
    return target


def load_personnel_list(file_path: Optional[Path] = None) -> List[PersonnelMember]:
    """Load the central personnel records from disk."""
    path = ensure_personnel_file(file_path)
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, list):
            return [PersonnelMember.model_validate(item) for item in data]
    except Exception:
        pass
    # Fallback to defaults
    return [PersonnelMember.model_validate(item) for item in DEFAULT_PERSONNEL]


def save_personnel_list(members: List[PersonnelMember], file_path: Optional[Path] = None) -> Path:
    """Save the list of personnel records to disk."""
    path = file_path or PERSONNEL_FILE
    path.parent.mkdir(parents=True, exist_ok=True)
    data = [m.model_dump() for m in members]
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2, ensure_ascii=False)
    return path


def get_all_personnel(file_path: Optional[Path] = None) -> List[PersonnelMember]:
    """Get all personnel records."""
    return load_personnel_list(file_path)


def get_personnel_names(file_path: Optional[Path] = None) -> List[str]:
    """Get list of English names for UI dropdown options."""
    personnel = load_personnel_list(file_path)
    return [p.name_en for p in personnel if p.name_en]


def get_personnel_by_name(name: str, file_path: Optional[Path] = None) -> Optional[PersonnelMember]:
    """
    Lookup a personnel record by English name, Bangla name, or name variant.
    Handles 'জনাব ' prefixes and spelling variations (e.g., কায়সুল / কয়সুল).
    """
    if not name:
        return None
    raw = name.strip()
    clean = raw.lower()
    clean_no_jonab = raw.replace("জনাব", "").strip().lower()

    personnel_list = load_personnel_list(file_path)

    # 1. Exact match on name_en or name_bn
    for p in personnel_list:
        if p.name_en.strip().lower() == clean:
            return p
        if p.name_bn and p.name_bn.strip() == raw:
            return p

    # 2. Match without 'জনাব' prefix or case-insensitive Bangla/English match
    for p in personnel_list:
        p_bn_no_jonab = (p.name_bn or "").replace("জনাব", "").strip().lower()
        if p_bn_no_jonab and p_bn_no_jonab == clean_no_jonab:
            return p
        if (p.name_bn or "").strip().lower() == clean:
            return p

    # 3. Handle specific transliteration/spelling variations
    if "কয়সুল" in raw or "kayesul" in clean or "koysul" in clean:
        for p in personnel_list:
            if "koysul" in p.name_en.lower():
                return p
    if "emon" in clean or "ইমন" in raw:
        for p in personnel_list:
            if "emon" in p.name_en.lower():
                return p

    return None


def add_or_update_personnel(member: PersonnelMember, file_path: Optional[Path] = None) -> None:
    """Add a new personnel record or update an existing one matching on name_en."""
    current = load_personnel_list(file_path)
    found = False
    clean = member.name_en.strip().lower()
    for idx, p in enumerate(current):
        if p.name_en.strip().lower() == clean:
            current[idx] = member
            found = True
            break
    if not found:
        current.append(member)
    save_personnel_list(current, file_path)


def get_default_estimate_personnel(file_path: Optional[Path] = None) -> EstimatePersonnel:
    """
    Construct the default EstimatePersonnel structure matching the reference sample:
    Table 1:
      - Member Secretary: Md. Arkiarem Chowdhury Emon
      - Member 1: Tareque Ahmed
      - Member 2: Abhijit Chandra Paul
      - Chairperson: Md. Koysul Bari
    Table 2:
      - Proposed by: Md. Arkiarem Chowdhury Emon
      - Certified by: Md. Koysul Bari
      - Approved by: Mahmud Hasan
    """
    sec = get_personnel_by_name("Md. Arkiarem Chowdhury Emon", file_path)
    m1 = get_personnel_by_name("Tareque Ahmed", file_path)
    m2 = get_personnel_by_name("Abhijit Chandra Paul", file_path)
    chair = get_personnel_by_name("Md. Koysul Bari", file_path)
    appr = get_personnel_by_name("Mahmud Hasan", file_path)

    return EstimatePersonnel(
        member_secretary=sec,
        member_1=m1,
        member_2=m2,
        chairperson=chair,
        proposed_by=sec,
        certified_by=chair,
        approved_by=appr,
        prepared_by=sec,
        checked_by=chair,
        members=[p for p in (sec, m1, m2, chair, appr) if p is not None],
    )


def get_default_bazar_committee_personnel(file_path: Optional[Path] = None) -> BazarCommitteePersonnel:
    """
    Construct the default BazarCommitteePersonnel structure matching the official reference samples:
    - Convener (President): Md. Koysul Bari (Executive Engineer, MMD-1)
    - Member 1: Md. Rezaul Karim (Assistant Engineer, EMD-2)
    - Member 2: Md. Kamrul Hasan (Assistant Engineer, EMD-1)
    - Member Secretary: Md. Arkiarem Chowdhury Emon (Assistant Engineer, MMD-1)
    - Ordering Authority: Md. Koysul Bari (Executive Engineer, MMD-1)
    """
    convener = get_personnel_by_name("Md. Koysul Bari", file_path)
    m1 = get_personnel_by_name("Md. Rezaul Karim", file_path)
    m2 = get_personnel_by_name("Md. Kamrul Hasan", file_path)
    sec = get_personnel_by_name("Md. Arkiarem Chowdhury Emon", file_path)
    auth = convener

    members = [p for p in (convener, m1, m2, sec) if p is not None]
    return BazarCommitteePersonnel(
        president=convener,
        member_1=m1,
        member_2=m2,
        member_secretary=sec,
        ordering_authority=auth,
        members=members,
    )
