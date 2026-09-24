# Quotation Preparation System

A modular Windows desktop application for automating the preparation of procurement estimates, supplier quotations, comparative price evaluations, and output document generation in DOCX and PDF.

---

## 1. Procurement Architecture & Core Calculation Engine

The system strictly follows verified public procurement standards:

```text
                    PROCUREMENT INPUT
                           │
                           ▼
                 ┌───────────────────┐
                 │   Item Data Model │
                 │                   │
                 │ Description       │
                 │ Quantity          │
                 │ Unit              │
                 │ Base Rate         │
                 └─────────┬─────────┘
                           │
             ┌─────────────┴─────────────┐
             ▼                           ▼
      ┌──────────────┐           ┌────────────────┐
      │   ESTIMATE   │           │   QUOTATIONS   │
      └──────┬───────┘           └───────┬────────┘
             │                           │
             ▼                           ▼
      Qty × Base Rate             Supplier Unit Rates
             │                           │
             ▼                           ▼
       Item Subtotal                Q1 / Q2 / Q3
             │                           │
             ▼                           ▼
      +17% additions              Quotation Totals
             │
             ▼
       +10% VAT
             │
             ▼
       Grand Estimate
```

### A. Official Estimate Calculation
1. **Line Total:** $\text{Quantity} \times \text{Base Unit Rate}$
2. **Items Subtotal:** $\sum (\text{Quantity} \times \text{Base Unit Rate})$
3. **Statutory & Overhead Additions:**
   - Contractor Profit: $10\%$
   - Establishment Cost: $2\%$
   - Income Tax / AIT: $5\%$
   - Combined Addition: $10\% + 2\% + 5\% = 17\%$ of Subtotal
4. **Gross-Inclusive 10% VAT:**
   - $\text{Net Before VAT} = \text{Subtotal} + \text{Combined Addition}$
   - $\text{Grand Total} = \text{round}\left(\frac{\text{Net Before VAT}}{1 - 0.10}\right)$
   - $\text{VAT} = \text{Grand Total} - \text{Net Before VAT} = \text{Grand Total} \times 10\%$
   - *Example Verified (Sample Data):*
     - Subtotal = Tk 76,880
     - 17% Additions = Tk 13,070
     - Net Before VAT = Tk 89,950
     - 10% VAT = Tk 9,994
     - Grand Total = Tk 99,944

### B. Supplier Quotation Logic
* **Quotation Base:** Starts from the estimate's underlying item values **before** Profit, Establishment Cost, Income Tax, and VAT.
* **5-Column Schedule:**
  1. `µt bs` (SL No.)
  2. `gvjvgv‡ji weeiY` (Item Description)
  3. `cwigvY` (Quantity: constant `১` representing the supplier unit schedule)
  4. `GKK` (Unit)
  5. ``i` (Supplier Unit Rate)
* **Quotation Total:** $\sum (\text{Supplier Unit Rates})$
* Quotations **never** display the estimate's profit/overhead/tax/VAT rows.

### C. Modes: Actual vs. Planning / Simulation
* **Actual Supplier Quotation Mode:** User records actual quotation values provided by suppliers.
* **Simulation Mode:** User tests hypothetical rate scenarios (e.g. $+3\%$, $+7\%$). Outputs are prominently watermarked:
  `[ SIMULATION / NOT AN ACTUAL SUPPLIER QUOTATION ]`

---

## 2. Directory Structure

```text
D:\Quotation Preparation\
│
├── config/                   # Configuration settings and category definitions
│   ├── categories.json
│   └── settings.py
│
├── samples/                  # Master reference documents (uploaded once)
│   ├── stationery/
│   │   ├── estimate/         # estimate-stationary.docx (Authoritative reference)
│   │   └── quotation/        # Stationary-1.docx (Authoritative reference)
│   ├── electrical_supply/
│   ├── general_supply/
│   ├── mechanical_supply/
│   ├── other/
│   └── vehicle_repair/
│
├── templates/                # Reusable document pads
│   ├── estimate_formats/
│   └── quotation_pads/
│       └── stationery/
│           ├── Stationary-1.docx  # Supplier 1 Pad (EMF vector header)
│           ├── Stationary-2.docx  # Supplier 2 Pad (JPG header)
│           └── Stationary-3.docx  # Supplier 3 Pad (Clean text header)
│
├── src/
│   ├── core/
│   │   ├── models.py         # Normalized Pydantic domain models
│   │   ├── calculator.py     # Pure business logic and calculation engine
│   │   ├── bangla_words.py   # Dynamic Bengali number & currency-to-words converter
│   │   └── validation.py     # Input and request validation rules
│   ├── generators/
│   │   ├── docx_generator.py # High-fidelity Word document generation engine
│   │   └── pdf_converter.py  # Native Windows PDF export interface
│   └── ui/
│       └── main_window.py    # Desktop GUI window interface
│
├── output/                   # Generated documents (git-ignored)
├── tests/                    # Automated unit and integration test suite
├── main.py                   # Application entry point and verification
├── requirements.txt          # Python dependencies
└── .gitignore                # Git exclusions
```

---

## 3. Automated Testing

Run the complete test suite:

```powershell
python -m unittest discover tests
```

Tests verify:
- Accurate calculation reproduction against sample reference data.
- Centralized rounding policy (`ROUND_HALF_UP`).
- Bengali number and currency-to-words conversion.
- Input validation (missing fields, duplicate serials, negative values).
- DOCX document generation without modifying templates or samples.

---

## 4. Running the System Verification

```powershell
python main.py
```
