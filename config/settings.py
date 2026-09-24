import os
from pathlib import Path

# Base Paths
BASE_DIR = Path(__file__).resolve().parent.parent
CONFIG_DIR = BASE_DIR / "config"
TEMPLATES_DIR = BASE_DIR / "templates"
QUOTATION_PADS_DIR = TEMPLATES_DIR / "quotation_pads"
ESTIMATE_FORMATS_DIR = TEMPLATES_DIR / "estimate_formats"
OUTPUT_DIR = BASE_DIR / "output"

# Ensure crucial directories exist
for path in [CONFIG_DIR, TEMPLATES_DIR, QUOTATION_PADS_DIR, ESTIMATE_FORMATS_DIR, OUTPUT_DIR]:
    path.mkdir(parents=True, exist_ok=True)

# Application Metadata
APP_NAME = "Quotation Preparation System"
APP_VERSION = "0.1.0"
