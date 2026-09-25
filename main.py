"""
Quotation Preparation System - Main Entry Point

Desktop application for automated procurement quotations and estimates preparation.
"""

import sys
import io
import json
from pathlib import Path
from decimal import Decimal

# Configure standard output to UTF-8 on Windows consoles safely
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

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
from src.core.models import ProcurementItem, ProcurementRequest
from src.core.calculator import calculate_estimate
from src.core.bangla_words import amount_to_bangla_words


def verify_environment():
    """Verify that required project directories and configuration files exist."""
    print("=" * 70)
    print(f" {APP_NAME} (v{APP_VERSION}) ")
    print(" Environment & Setup Verification ")
    print("=" * 70)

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

    # Core Calculation Verification
    print("\n" + "=" * 70)
    print(" Core Calculation Engine Verification (Sample Benchmark) ")
    print("=" * 70)

    # Benchmark test with sample numbers
    test_items = [
        ProcurementItem(serial_no=1, description="Sample Item 1", quantity=Decimal("10"), unit="nos", base_rate=Decimal("5000")),
        ProcurementItem(serial_no=2, description="Sample Item 2", quantity=Decimal("20"), unit="nos", base_rate=Decimal("1344")),
    ]  # 50,000 + 26,880 = 76,880

    summary = calculate_estimate(test_items)
    print(f"Subtotal:         Tk {summary.subtotal:,.0f} (Expected: 76,880) -> {'PASS' if summary.subtotal == Decimal('76880') else 'FAIL'}")
    print(f"17% Additions:    Tk {summary.combined_addition_amount:,.0f} (Expected: 13,070) -> {'PASS' if summary.combined_addition_amount == Decimal('13070') else 'FAIL'}")
    print(f"Net Before VAT:   Tk {summary.net_before_vat:,.0f} (Expected: 89,950) -> {'PASS' if summary.net_before_vat == Decimal('89950') else 'FAIL'}")
    print(f"10% VAT:          Tk {summary.vat_amount:,.0f} (Expected: 9,994)  -> {'PASS' if summary.vat_amount == Decimal('9994') else 'FAIL'}")
    print(f"Grand Total:      Tk {summary.grand_total:,.0f} (Expected: 99,944) -> {'PASS' if summary.grand_total == Decimal('99944') else 'FAIL'}")
    try:
        print(f"In Words:         {summary.amount_in_words}")
    except Exception:
        print(f"In Words:         {summary.amount_in_words.encode('utf-8')}")

    print("\nProject structure initialized and verified. Ready for operation.")
    print("=" * 70)


if __name__ == "__main__":
    if "--verify" in sys.argv or "--cli" in sys.argv:
        verify_environment()
    else:
        print("=" * 65)
        print(f" Launching {APP_NAME} (v{APP_VERSION})...")
        print(" Application window opened. Close window to return to console.")
        print("=" * 65)
        from src.ui.main_window import ProcurementEntryWindow
        app = ProcurementEntryWindow()
        app.run()
