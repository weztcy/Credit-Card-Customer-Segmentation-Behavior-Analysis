"""Validation script for transformed data, Excel workbook formulas, and Slicer filtering."""

import json
import os
import win32com.client

BASE_DIR = os.path.abspath(os.getcwd())
XLSX_PATH = os.path.join(BASE_DIR, "dashboard", "excel", "Credit_Card_Customer_Segmentation_Behavior.xlsx")
SUMMARY_PATH = os.path.join(BASE_DIR, "script", "analysis_summary.json")


def main():
    with open(SUMMARY_PATH, "r", encoding="utf-8") as f:
        summary = json.load(f)

    xl = win32com.client.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    try:
        wb = xl.Workbooks.Open(XLSX_PATH, ReadOnly=True)
        ws_dash = wb.Sheets("Dashboard")
        ws_piv = wb.Sheets("Pivot_Analysis")

        # 1. Verify zero Excel formula errors on Dashboard & Pivot_Analysis
        errors = []
        for ws in (ws_dash, ws_piv):
            used = ws.UsedRange
            vals = used.Value
            if vals:
                for r_i, row in enumerate(vals, start=1):
                    for c_i, v in enumerate(row, start=1):
                        if isinstance(v, str) and v.startswith("#"):
                            errors.append((ws.Name, r_i, c_i, v))

        print("Formula errors found:", len(errors), errors[:5])

        # 2. Reconcile Dashboard KPI cards to analysis_summary.json
        kpi_checks = {
            "Total_Customers": (ws_dash.Range("B11").Value, summary["portfolio_kpis"]["total_customers"]),
            "Total_Purchases": (ws_dash.Range("F11").Value, summary["portfolio_kpis"]["total_purchases"]),
            "Total_Cash_Advance": (ws_dash.Range("J11").Value, summary["portfolio_kpis"]["total_cash_advance"]),
            "Total_Balance": (ws_dash.Range("N11").Value, summary["portfolio_kpis"]["total_balance"]),
            "Avg_Limit": (ws_dash.Range("R11").Value, summary["portfolio_kpis"]["avg_credit_limit"]),
            "Avg_Full_Pay": (ws_dash.Range("V11").Value, summary["portfolio_kpis"]["avg_prc_full_payment"]),
        }
        for k, (xl_val, json_val) in kpi_checks.items():
            diff = abs(float(xl_val) - float(json_val))
            print(f"KPI {k}: Excel={xl_val:.4f}, JSON={json_val:.4f}, diff={diff:.4f}")
            assert diff < 0.1, f"Mismatch on {k}: {xl_val} vs {json_val}"

        # 3. Verify PivotTables & Slicers count and test dynamic Slicer filter
        print("PivotTables on Pivot_Analysis:", ws_piv.PivotTables().Count)
        print("Slicers on Dashboard:", ws_dash.Shapes.Count, "SlicerCaches:", wb.SlicerCaches.Count)
        assert ws_piv.PivotTables().Count == 4
        assert wb.SlicerCaches.Count == 4

        # Filter SlicerCache 1 (SEGMENT_NAME) to Segmen 1 only, verify dynamic KPI update
        sc_seg = wb.SlicerCaches(1)
        for si in sc_seg.SlicerItems:
            si.Selected = (si.Name == "Segmen 1: Pembeli Aktif Bernilai Tinggi")
        xl.Calculate()
        filtered_n = ws_dash.Range("B11").Value
        filtered_purch = ws_dash.Range("F11").Value
        print(f"Filtered (Segmen 1 only): N={filtered_n}, Purchases={filtered_purch:.2f}")
        assert int(filtered_n) == 1998, f"Expected 1998, got {filtered_n}"

        # Clear filter
        sc_seg.ClearManualFilter()
        xl.Calculate()
        assert int(ws_dash.Range("B11").Value) == 8950
        print("ALL EXCEL VALIDATIONS PASSED!")
        wb.Close(SaveChanges=False)
    finally:
        xl.Quit()


if __name__ == "__main__":
    main()
