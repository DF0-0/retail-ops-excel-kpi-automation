# Retail Operations KPI Dashboard & Automated Excel Data-Cleaning Pipeline

![Tests](https://img.shields.io/badge/Tests-3%2F3%20Passing-10B981)
![Python](https://img.shields.io/badge/Python-openpyxl-059669?logo=python&logoColor=white)
![Excel](https://img.shields.io/badge/Excel%20%2F%20Sheets-100%25%20Live%20Formulas-10B981)
![License](https://img.shields.io/badge/License-MIT-2563EB)

<p align="center">
  <img src="docs/preview.png" alt="Retail Operations KPI Dashboard Preview" width="880" />
</p>

## Overview
An automated **Python (`openpyxl`) + Excel / Google Sheets** data operations pipeline that transforms messy, raw multi-store retail CSV exports into a clean, error-free **Executive KPI Dashboard** with dynamic formulas (`SUMIF`, `COUNTIFS`, `AVERAGEIF`, margin %, and automated stock replenishment alerts).

### Problems Solved
- **Composite-Key Deduplication:** Purges duplicate POS/store transactions (`Record_ID + Store_ID + SKU`).
- **Date & Numeric Normalization:** Converts mixed text/US/EU dates (`10/2/26`, `05-Oct-2026`, `Nov 1 2026`) into strict ISO-8601 (`YYYY-MM-DD`) and strips currency strings (`$`, `USD`, `"64 units"`, comma decimals).
- **Master Referential Integrity:** Backfills missing/blank Regions directly from the Store Master table (`STR-001` – `STR-012`) and standardizes abbreviated categories.
- **Live Executive Formulas & Reorder Alerts:** Calculates Gross Revenue, COGS, Gross Profit, Margin %, and dynamic stock flags (`REORDER NOW` / `LOW STOCK` / `HEALTHY`) directly inside Excel without hardcoded outputs.

---

## Project Structure
```text
retail-ops-excel-kpi-automation/
├── src/
│   └── retail_kpi_pipeline.py                      # End-to-end CSV cleaner & Excel KPI generator CLI
├── data/
│   └── raw_messy_retail_export.csv                 # Realistic messy multi-store retail CSV export
├── deliverables/
│   └── 04_Retail_Operations_KPI_Dashboard.xlsx     # Final 4-tab live-formula Executive Workbook
├── tests/
│   └── test_retail_pipeline.py                     # Automated unit & Excel formula verification tests
├── docs/preview.png                                # Visual dashboard showcase
```

---

## Quick Start
```bash
pip install -r requirements.txt

# Run the cleaning + dashboard generation pipeline on raw messy CSV data
python src/retail_kpi_pipeline.py data/raw_messy_retail_export.csv --output deliverables/Generated_Retail_KPI_Dashboard.xlsx

# Run automated cleaning & formula verification tests
python -m unittest discover -s tests -v
```

---

## Author
**David Farías** — Excel/Google Sheets Automation, Data Cleaning & Retail Operations  
- Upwork Profile (Rising Talent): https://www.upwork.com/freelancers/~0170d74eb219325d3e
