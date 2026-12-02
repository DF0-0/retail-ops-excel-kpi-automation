import os
import sys
import tempfile
import unittest
import openpyxl

sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "src"))
import retail_kpi_pipeline as rkp


class TestRetailKPIPipeline(unittest.TestCase):
    def test_date_and_number_cleaning(self):
        self.assertEqual(rkp.parse_iso_date("10/2/26"), "2026-10-02")
        self.assertEqual(rkp.parse_iso_date("05-Oct-2026"), "2026-10-05")
        self.assertEqual(rkp.parse_iso_date("Nov 1 2026"), "2026-11-01")
        self.assertEqual(rkp.parse_number("$14.50 "), 14.5)
        self.assertEqual(rkp.parse_number("USD 19.90"), 19.9)
        self.assertEqual(rkp.parse_number("4,20"), 4.2)
        self.assertEqual(rkp.parse_number("64 units"), 64.0)

    def test_stock_status_thresholds(self):
        self.assertEqual(rkp.classify_stock(20, 35), "REORDER NOW")
        self.assertEqual(rkp.classify_stock(45, 35), "LOW STOCK")
        self.assertEqual(rkp.classify_stock(80, 35), "HEALTHY")

    def test_end_to_end_csv_to_excel(self):
        base = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        raw_csv = os.path.join(base, "data", "raw_messy_retail_export.csv")
        records, audit = rkp.clean_retail_csv(raw_csv)
        self.assertGreater(audit["duplicates_removed"], 0)
        self.assertGreater(audit["dates_fixed"], 0)
        self.assertGreater(audit["regions_backfilled"], 0)
        self.assertEqual(len(records), audit["cleaned_rows"])

        with tempfile.TemporaryDirectory() as tmp:
            out_xlsx = os.path.join(tmp, "out.xlsx")
            rkp.build_workbook(records, audit, out_xlsx)
            wb = openpyxl.load_workbook(out_xlsx, data_only=False)
            self.assertIn("Executive_Dashboard", wb.sheetnames)
            self.assertIn("Clean_Operations_Data", wb.sheetnames)
            self.assertTrue(str(wb["Executive_Dashboard"]["B6"].value).startswith("=SUM("))
            self.assertTrue(str(wb["Clean_Operations_Data"]["R2"].value).startswith("=IF("))


if __name__ == "__main__":
    unittest.main()
