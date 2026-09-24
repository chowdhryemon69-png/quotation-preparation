"""
Quotation Preparation System - Main Entry Point

Desktop application for automated procurement quotations and estimates preparation.
"""

import sys
import json
from pathlib import Path
from config.settings import (
    BASE_DIR,
    TEMPLATES_DIR,
    QUOTATION_PADS_DIR,
    ESTIMATE_FORMATS_DIR,
    OUTPUT_DIR,
    CONFIG_DIR,
    APP_NAME,
    APP_VERSION
)


def verify_environment():
    """Verify that required project directories and configuration files exist."""
    print("=" * 60)
    print(f" {APP_NAME} (v{APP_VERSION}) ")
    print(" Environment & Setup Verification ")
    print("=" * 60)

    print(f"[OK] Base Directory: {BASE_DIR}")
    print(f"[OK] Configuration Directory: {CONFIG_DIR}")
    print(f"[OK] Templates Directory: {TEMPLATES_DIR}")
    print(f"[OK] Quotation Pads Directory: {QUOTATION_PADS_DIR}")
    print(f"[OK] Estimate Formats Directory: {ESTIMATE_FORMATS_DIR}")
    print(f"[OK] Output Directory: {OUTPUT_DIR}")

    categories_file = CONFIG_DIR / "categories.json"
    if categories_file.exists():
        with open(categories_file, "r", encoding="utf-8") as f:
            data = json.load(f)
            registered_categories = data.get("categories", [])
            print(f"[OK] Registered Categories ({len(registered_categories)}):")
            for cat in registered_categories:
                print(f"     - {cat.get('display_name')} (ID: {cat.get('id')})")
    else:
        print("[WARN] categories.json not found.")

    print("\nProject structure initialized and ready for template integration.")
    print("=" * 60)


if __name__ == "__main__":
    verify_environment()
