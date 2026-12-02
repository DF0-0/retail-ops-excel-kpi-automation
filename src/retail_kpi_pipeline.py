"""
Retail Operations Data Cleaning & Automated Excel KPI Dashboard Pipeline
Author: David Farias

Reads a raw messy multi-store retail CSV export, applies deterministic hygiene rules
(deduplication, ISO date parsing, numeric/currency cleanup, store-to-region backfill),
and generates a 4-tab live-formula Excel KPI Dashboard (.xlsx).

Usage:
  python src/retail_kpi_pipeline.py data/raw_messy_retail_export.csv --output deliverables/Retail_KPI_Output.xlsx
"""
import argparse
import csv
import os
import re
from datetime import datetime
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.chart import BarChart, Reference
from openpyxl.utils import get_column_letter

STORE_MASTER = {
    "STR-001": ("Santiago Centro", "Metro"),
    "STR-002": ("Maipu Plaza", "Metro"),
    "STR-003": ("Providencia Hub", "Metro"),
    "STR-004": ("Valparaiso Port", "Central"),
    "STR-005": ("Vina del Mar", "Central"),
    "STR-006": ("Rancagua Mall", "Central"),
    "STR-007": ("Antofagasta North", "North"),
    "STR-008": ("La Serena Coast", "North"),
    "STR-009": ("Iquique Express", "North"),
    "STR-010": ("Concepcion BioBio", "South"),
    "STR-011": ("Temuco Central", "South"),
    "STR-012": ("Puerto Montt Bay", "South"),
}

CATEGORY_ALIASES = {
    "perishable": "Perishables", "perishables": "Perishables",
    "beverage": "Beverages", "beverages": "Beverages",
    "pantry": "Pantry",
    "home care": "Home Care", "homecare": "Home Care",
    "electr.": "Electronics", "electronics": "Electronics",
}

DATE_FMTS = ["%Y-%m-%d", "%Y/%m/%d", "%m/%d/%y", "%m/%d/%Y", "%d-%b-%Y", "%b %d %Y", "%m.%d.%Y"]


def parse_iso_date(raw: str) -> str:
    val = (raw or "").strip()
    for fmt in DATE_FMTS:
        try:
            return datetime.strptime(val, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return val


def parse_number(raw: str) -> float:
    cleaned = re.sub(r"[^0-9.,-]", "", (raw or "").strip())
    if not cleaned:
        return 0.0
    if "," in cleaned and "." in cleaned:
        cleaned = cleaned.replace(",", "")
    elif "," in cleaned and len(cleaned.split(",")[-1]) == 2:
        cleaned = cleaned.replace(",", ".")
    else:
        cleaned = cleaned.replace(",", "")
    return abs(float(cleaned))


def classify_stock(ending_stock: int, reorder_pt: int) -> str:
    if ending_stock <= reorder_pt:
        return "REORDER NOW"
    if ending_stock <= reorder_pt * 1.5:
        return "LOW STOCK"
    return "HEALTHY"


def clean_retail_csv(csv_path: str):
    cleaned = []
    seen = set()
    audit_log = {"raw_rows": 0, "duplicates_removed": 0, "regions_backfilled": 0, "dates_fixed": 0}

    with open(csv_path, "r", encoding="utf-8") as f:
        for row in csv.DictReader(f):
            audit_log["raw_rows"] += 1
            rec_id = (row["record_id"] or "").strip().upper()
            store_id = (row["store_id"] or "").strip().upper()
            sku = (row["sku"] or "").strip().upper()
            key = (rec_id, store_id, sku)
            if key in seen:
                audit_log["duplicates_removed"] += 1
                continue
            seen.add(key)

            raw_date = (row["date"] or "").strip()
            iso_date = parse_iso_date(raw_date)
            if iso_date != raw_date:
                audit_log["dates_fixed"] += 1

            store_name, master_region = STORE_MASTER.get(store_id, (row.get("store_name", "").strip(), "Unknown"))
            raw_region = (row.get("region") or "").strip()
            if not raw_region or raw_region.upper() == "N/A":
                audit_log["regions_backfilled"] += 1
            region = master_region

            raw_cat = (row.get("category") or "").strip().lower()
            category = CATEGORY_ALIASES.get(raw_cat, raw_cat.title())

            units = int(round(parse_number(row["units_sold"])))
            price = round(parse_number(row["unit_price"]), 2)
            cost = round(parse_number(row["unit_cost"]), 2)
            ending_stock = int(round(parse_number(row["ending_stock"])))
            reorder_pt = int(round(parse_number(row["reorder_point"])))

            cleaned.append({
                "rec_id": rec_id,
                "date": iso_date,
                "store_id": store_id,
                "store_name": store_name,
                "region": region,
                "sku": sku,
                "product": " ".join((row["product_name"] or "").strip().split()),
                "category": category,
                "units": units,
                "price": price,
                "cost": cost,
                "ending_stock": ending_stock,
                "reorder_pt": reorder_pt,
            })

    audit_log["cleaned_rows"] = len(cleaned)
    return cleaned, audit_log


def build_workbook(records, audit_log, output_path: str):
    wb = openpyxl.Workbook()
    NAVY, SLATE, BORDER_CLR = "0F172A", "1E293B", "CBD5E1"
    thin = Side(style="thin", color=BORDER_CLR)
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def style_hdr(ws, row_idx, c1, c2, bg=NAVY):
        fill = PatternFill("solid", fgColor=bg)
        font = Font(name="Calibri", size=10.5, bold=True, color="FFFFFF")
        for c in range(c1, c2 + 1):
            cell = ws.cell(row=row_idx, column=c)
            cell.fill = fill
            cell.font = font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border
        ws.row_dimensions[row_idx].height = 26

    last_row = len(records) + 1

    ws_d = wb.active
    ws_d.title = "Executive_Dashboard"
    ws_d.views.sheetView[0].showGridLines = False
    ws_d.merge_cells("B2:H2")
    ws_d["B2"] = "RETAIL & MULTI-STORE OPERATIONS KPI DASHBOARD"
    ws_d["B2"].font = Font(name="Calibri", size=15, bold=True, color="FFFFFF")
    ws_d["B2"].fill = PatternFill("solid", fgColor=NAVY)
    ws_d["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_d.row_dimensions[2].height = 34

    kpis = [
        ("B", "Total Revenue", f"=SUM(Clean_Operations_Data!L2:L{last_row})", "059669", "$#,##0"),
        ("C", "Gross Profit", f"=SUM(Clean_Operations_Data!N2:N{last_row})", "2563EB", "$#,##0"),
        ("D", "Gross Margin %", "=IF(B6=0,0,C6/B6)", "0F766E", "0.0%"),
        ("E", "Total Units", f"=SUM(Clean_Operations_Data!I2:I{last_row})", "1E293B", "#,##0"),
        ("F", "Clean Rows", f"=COUNTA(Clean_Operations_Data!A2:A{last_row})", "4F46E5", "0"),
        ("G", "Reorder Alerts", f'=COUNTIF(Clean_Operations_Data!R2:R{last_row},"REORDER NOW")', "DC2626", "0"),
        ("H", "Low Stock", f'=COUNTIF(Clean_Operations_Data!R2:R{last_row},"LOW STOCK")', "D97706", "0"),
    ]
    for col, lbl, val, clr, fmt in kpis:
        ws_d[f"{col}5"] = lbl
        ws_d[f"{col}5"].font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        ws_d[f"{col}5"].fill = PatternFill("solid", fgColor=clr)
        ws_d[f"{col}5"].alignment = Alignment(horizontal="center", vertical="center")
        ws_d[f"{col}5"].border = border

        ws_d[f"{col}6"] = val
        ws_d[f"{col}6"].font = Font(name="Calibri", size=14, bold=True, color=clr)
        ws_d[f"{col}6"].fill = PatternFill("solid", fgColor="F8FAFC")
        ws_d[f"{col}6"].alignment = Alignment(horizontal="center", vertical="center")
        ws_d[f"{col}6"].number_format = fmt
        ws_d[f"{col}6"].border = border

    cat_hdrs = ["Category", "Units Sold", "Gross Revenue", "Gross Profit", "Margin %", "Reorder Alerts"]
    for idx, h in enumerate(cat_hdrs, 2):
        ws_d.cell(row=9, column=idx, value=h)
    style_hdr(ws_d, 9, 2, 7, SLATE)

    categories = ["Perishables", "Beverages", "Pantry", "Home Care", "Electronics"]
    for i, cat in enumerate(categories, 10):
        ws_d.cell(row=i, column=2, value=cat).font = Font(name="Calibri", size=10, bold=True)
        ws_d.cell(row=i, column=3, value=f'=SUMIF(Clean_Operations_Data!$H$2:$H${last_row},B{i},Clean_Operations_Data!$I$2:$I${last_row})').number_format = "#,##0"
        ws_d.cell(row=i, column=4, value=f'=SUMIF(Clean_Operations_Data!$H$2:$H${last_row},B{i},Clean_Operations_Data!$L$2:$L${last_row})').number_format = "$#,##0"
        ws_d.cell(row=i, column=5, value=f'=SUMIF(Clean_Operations_Data!$H$2:$H${last_row},B{i},Clean_Operations_Data!$N$2:$N${last_row})').number_format = "$#,##0"
        ws_d.cell(row=i, column=6, value=f'=IF(D{i}=0,0,E{i}/D{i})').number_format = "0.0%"
        ws_d.cell(row=i, column=7, value=f'=COUNTIFS(Clean_Operations_Data!$H$2:$H${last_row},B{i},Clean_Operations_Data!$R$2:$R${last_row},"REORDER NOW")').number_format = "0"
        for col in range(2, 8):
            ws_d.cell(row=i, column=col).border = border

    ch = BarChart()
    ch.type = "col"
    ch.title = "Revenue vs. Gross Profit by Category"
    ch.add_data(Reference(ws_d, min_col=4, max_col=5, min_row=9, max_row=14), titles_from_data=True)
    ch.set_categories(Reference(ws_d, min_col=2, min_row=10, max_row=14))
    ws_d.add_chart(ch, "B17")

    for col, w in [(1, 3), (2, 18), (3, 15), (4, 15), (5, 15), (6, 14), (7, 15), (8, 15)]:
        ws_d.column_dimensions[get_column_letter(col)].width = w

    ws_c = wb.create_sheet("Clean_Operations_Data")
    c_hdrs = [
        "Record_ID", "Date", "Store_ID", "Store_Name", "Region", "SKU", "Product_Name", "Category",
        "Units_Sold", "Unit_Price", "Unit_Cost", "Gross_Revenue", "COGS", "Gross_Profit", "Margin_%",
        "Ending_Stock", "Reorder_Point", "Stock_Status"
    ]
    ws_c.append(c_hdrs)
    style_hdr(ws_c, 1, 1, len(c_hdrs), NAVY)
    ws_c.freeze_panes = "A2"
    ws_c.auto_filter.ref = f"A1:R{last_row}"

    for idx, r in enumerate(records, 2):
        ws_c.append([
            r["rec_id"], r["date"], r["store_id"], r["store_name"], r["region"],
            r["sku"], r["product"], r["category"], r["units"], r["price"], r["cost"],
            f"=I{idx}*J{idx}", f"=I{idx}*K{idx}", f"=L{idx}-M{idx}", f"=IF(L{idx}=0,0,N{idx}/L{idx})",
            r["ending_stock"], r["reorder_pt"],
            f'=IF(P{idx}<=Q{idx},"REORDER NOW",IF(P{idx}<=Q{idx}*1.5,"LOW STOCK","HEALTHY"))'
        ])
        for col in range(1, len(c_hdrs) + 1):
            ws_c.cell(row=idx, column=col).border = border

    ws_q = wb.create_sheet("Pipeline_Audit_Log")
    ws_q.append(["Metric", "Value"])
    style_hdr(ws_q, 1, 1, 2, SLATE)
    for k, v in audit_log.items():
        ws_q.append([k, v])

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    wb.save(output_path)


def main():
    parser = argparse.ArgumentParser(description="Clean messy retail CSV and build automated Excel KPI Dashboard.")
    parser.add_argument("input_csv", help="Path to raw messy retail CSV")
    parser.add_argument("--output", default="deliverables/Generated_Retail_KPI_Dashboard.xlsx", help="Output .xlsx path")
    args = parser.parse_args()

    records, audit = clean_retail_csv(args.input_csv)
    build_workbook(records, audit, args.output)
    print(f"Processed {audit['raw_rows']} raw rows -> {audit['cleaned_rows']} clean rows "
          f"(removed {audit['duplicates_removed']} dupes, fixed {audit['dates_fixed']} dates, backfilled {audit['regions_backfilled']} regions) "
          f"-> {args.output}")


if __name__ == "__main__":
    main()
