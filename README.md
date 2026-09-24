# Quotation Preparation System

A modular Windows desktop application built with Python to automate the preparation of procurement quotations (3 competitive vendor quotations) and official procurement estimates.

---

## 1. Architecture Overview

The system is organized into decoupled layers following clean software architecture principles:

```
┌────────────────────────────────────────────────────────┐
│                   Desktop UI Layer                     │
│         (PySide6 / Windows GUI Forms & Inputs)         │
└───────────────────────────┬────────────────────────────┘
                            │ (User Input Data)
                            ▼
┌────────────────────────────────────────────────────────┐
│                 Core Calculation Layer                 │
│    (Pure Business Logic, Price Allocation, Formulas)   │
│   * Completely decoupled from Word/Excel/PDF files *   │
└───────────────────────────┬────────────────────────────┘
                            │ (Structured Data Context)
                            ▼
┌────────────────────────────────────────────────────────┐
│              Document Generation Layer                 │
│         (docxtpl / python-docx / openpyxl)             │
│   * Injects data into exact original layout pads *     │
└───────────────────────────┬────────────────────────────┘
                            │ (Generated DOCX / XLSX)
                            ▼
┌────────────────────────────────────────────────────────┐
│                 Export & PDF Layer                     │
│    (Windows COM / pywin32 native PDF conversion)       │
└────────────────────────────────────────────────────────┘
```

---

## 2. Directory Structure

```
F:\Emon\Quotation Preparation\
│
├── config/
│   ├── __init__.py
│   ├── settings.py           # Base directories, app constants, paths
│   └── categories.json       # Category registry and template path mappings
│
├── src/
│   ├── __init__.py
│   ├── core/                 # Business logic and domain models
│   │   ├── __init__.py
│   │   ├── models.py         # Data contracts (ProcurementRequest, QuotationData, etc.)
│   │   └── calculator.py     # BaseCalculationEngine interface (rules plugged in later)
│   │
│   ├── generators/           # Template rendering and document creation
│   │   ├── __init__.py
│   │   ├── docx_generator.py # DOCX template rendering engine (docxtpl)
│   │   └── pdf_converter.py  # Native Windows PDF export interface
│   │
│   └── ui/                   # Windows Desktop UI
│       ├── __init__.py
│       └── main_window.py    # Desktop GUI window interface
│
├── templates/                # Original template store (preserving original formats)
│   ├── quotation_pads/       # Quotation pad templates (.docx / .xlsx)
│   │   ├── stationery/
│   │   ├── vehicle_repair/
│   │   ├── mechanical_supply/
│   │   ├── electrical_supply/
│   │   ├── general_supply/
│   │   └── other/
│   │
│   └── estimate_formats/     # Estimate templates (.docx / .xlsx)
│       ├── stationery/
│       ├── vehicle_repair/
│       ├── mechanical_supply/
│       ├── electrical_supply/
│       ├── general_supply/
│       └── other/
│
├── output/                   # Target directory for generated quotations and estimates
├── main.py                   # Application verification & entry point
├── requirements.txt          # Python dependencies
└── README.md                 # Project documentation & guidelines
```

---

## 3. Recommended Python Libraries

| Library | Role | Rationale |
| :--- | :--- | :--- |
| **`PySide6`** | Desktop GUI | Official Qt for Python framework. Native look and feel on Windows, rock-solid table views, DPI scaling, and professional enterprise appearance. |
| **`docxtpl`** | DOCX Generation | Wraps `python-docx` with Jinja2 templating. It enables using your **exact original Word files** as templates with placeholders (e.g., `{{ item.name }}`), guaranteeing 100% preservation of fonts, margins, headers, and letterhead logos. |
| **`python-docx`** | Low-level Word manipulation | Used alongside `docxtpl` for programmatic table row manipulation or dynamic cell formatting. |
| **`openpyxl`** | Spreadsheet Generation | Used if any estimate format or quotation schedule is in Microsoft Excel format (`.xlsx`). |
| **`pywin32`** | Native PDF Conversion | Uses Windows COM automation to drive Word/Excel to export PDFs directly. Delivers 100% fidelity without formatting bugs common in 3rd-party rendering engines. |
| **`pydantic`** | Data Validation | Enforces strict validation on procurement numbers, quantities, and user inputs. |
| **`pyinstaller`** | Distribution | Packages the Python application into a standalone `.exe` for distribution on Windows machines. |

---

## 4. How Quotation Templates Are Organized

Templates are organized by **category**:
- Each procurement category has its own folder in `templates/quotation_pads/<category_id>/`.
- Inside each category folder, you can place the 3 distinct quotation pad files (for example, `pad_1.docx`, `pad_2.docx`, `pad_3.docx`).
- This design ensures you can keep individual letterheads, vendor designs, or official pads completely separate for each category.

---

## 5. How Different Procurement Categories Are Handled

- **Registry Driven (`config/categories.json`)**: Categories are registered in a central JSON configuration. Adding a new category requires only adding an entry to this file and creating the corresponding folder.
- **Custom Schema & Fields**: Certain categories may have specialized fields (for example, Vehicle Repair may require Vehicle Registration Number or Odometer reading, whereas Stationery requires standard item lists). The data model uses extensible metadata fields (`extra_fields`) so each category can handle unique fields without altering the core system.
- **Category-specific Templates**: The system matches the user's selected category to its designated quotation pads and estimate sheet automatically.

---

## 6. Separation of Calculation Logic from Document Generation

The application strictly separates **computation** from **presentation**:
1. **Input Phase**: The user enters the procurement items and the Total Estimated Cost via the UI.
2. **Calculation Engine (`src/core/calculator.py`)**: 
   - A pure Python calculation function processes the figures according to your exact procurement and distribution rules.
   - It outputs pure data structures (`QuotationData`, `EstimateData`) containing resolved quantities, unit prices, sub-totals, and grand totals.
   - It has **zero dependency** on Word, Excel, or UI code.
3. **Template Engine (`src/generators/docx_generator.py`)**:
   - Takes the output data dictionary and passes it directly to `docxtpl`.
   - Replaces the placeholders in your original documents without touching any calculations.

---

## 7. Next Step: Adding Your First Quotation-Pad Template

The project structure is ready. In the next step:
1. Provide your first quotation-pad template file (e.g. `.docx`).
2. Indicate which category it belongs to (e.g., `stationery`, `vehicle_repair`, etc.).
3. We will inspect its layout, table structure, and fields to prepare the exact placeholder mapping.
