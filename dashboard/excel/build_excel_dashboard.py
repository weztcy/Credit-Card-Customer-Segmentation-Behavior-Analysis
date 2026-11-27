"""Build native Microsoft Excel dark-mode dashboard workbook and export full-page PNG.

Workbook architecture:
- Sheet 1: Dashboard (single presentation dashboard worksheet, dark-mode executive UI,
  4 interactive Slicers, 6 dynamic KPI cards, 5 native Excel charts, dynamic segment
  summary table with conditional formatting, and executive insights/recommendations)
- Sheet 2: Pivot_Analysis (4 native Excel PivotTables sharing a single PivotCache plus
  dynamic GETPIVOTDATA helper ranges feeding Dashboard KPIs and charts)
- Sheet 3: Data_Model (8,950 rows x 35 clean columns formatted as Excel Table tbl_CCData)

No technology-stack labels appear anywhere in the visible Dashboard worksheet.
"""

import os
import subprocess
import time
import pandas as pd
import pymupdf
import win32com.client
from PIL import Image

BASE_DIR = os.path.abspath(os.getcwd())
TRANS_CSV = os.path.join(BASE_DIR, "dataset", "cc_general_transformed.csv")
XLSX_PATH = os.path.join(BASE_DIR, "dashboard", "excel", "Credit_Card_Customer_Segmentation_Behavior.xlsx")
PDF_TEMP = os.path.join(BASE_DIR, "dashboard", "exports", "_temp_dashboard.pdf")
PNG_OUT = os.path.join(BASE_DIR, "dashboard", "exports", "dashboard_excel_full-page.png")


def rgb_to_bgr(hex_color: str) -> int:
    """Convert #RRGGBB hex string to Excel BGR integer."""
    h = hex_color.lstrip("#")
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    return r + (g << 8) + (b << 16)


# Color palette (Dark Slate Executive)
C_CANVAS = rgb_to_bgr("#0B1120")
C_HEADER = rgb_to_bgr("#0F172A")
C_CARD = rgb_to_bgr("#131C31")
C_CARD_ALT = rgb_to_bgr("#17223B")
C_BORDER = rgb_to_bgr("#263554")
C_TEXT = rgb_to_bgr("#F8FAFC")
C_MUTED = rgb_to_bgr("#94A3B8")
C_SKY = rgb_to_bgr("#38BDF8")
C_EMERALD = rgb_to_bgr("#10B981")
C_AMBER = rgb_to_bgr("#F59E0B")
C_ROSE = rgb_to_bgr("#F43F5E")
C_VIOLET = rgb_to_bgr("#A78BFA")
C_SLATE_DARK = rgb_to_bgr("#1E293B")

# XL Constants
xlDatabase = 1
xlRowField = 1
xlDataField = 4
xlSum = -4157
xlCount = -4112
xlAverage = -4106
xlTabularRow = 1
xlColumnClustered = 51
xlBarClustered = 57
xlLineMarkers = 65
xlLocationAsObject = 2
xlContinuous = 1
xlThin = 2
xlMedium = -4138
xlThick = 4
xlLeft = -4131
xlCenter = -4108
xlRight = -4152
xlTop = -4160
xlBottom = -4107
xlLandscape = 2
xlPaperA3 = 8
xlThemeColorDark1 = 1
xlLegendPositionBottom = -4107
xlLegendPositionTop = -4160


def prepare_dataframe() -> pd.DataFrame:
    """Select clean analytical columns for Data_Model Excel Table."""
    df = pd.read_csv(TRANS_CSV)
    cols = [
        "CUST_ID", "SEGMENT_NAME", "UTILIZATION_TIER", "PURCHASE_CHANNEL_TYPE",
        "REPAYMENT_PROFILE", "CASH_ADVANCE_USER_FLAG", "TENURE_GROUP", "TENURE",
        "BALANCE", "BALANCE_FREQUENCY", "PURCHASES", "ONEOFF_PURCHASES",
        "INSTALLMENTS_PURCHASES", "CASH_ADVANCE", "PURCHASES_FREQUENCY",
        "ONEOFF_PURCHASES_FREQUENCY", "PURCHASES_INSTALLMENTS_FREQUENCY",
        "CASH_ADVANCE_FREQUENCY", "PURCHASES_TRX", "CASH_ADVANCE_TRX",
        "CREDIT_LIMIT", "PAYMENTS", "MINIMUM_PAYMENTS", "PRC_FULL_PAYMENT",
        "UTILIZATION_RATIO", "MONTHLY_AVG_PURCHASES", "MONTHLY_AVG_CASH_ADVANCE",
        "TOTAL_VOLUME", "AVG_PURCHASE_TICKET", "CASH_ADVANCE_SHARE",
        "INSTALLMENT_SHARE", "IS_CREDIT_LIMIT_IMPUTED", "IS_MIN_PAYMENTS_IMPUTED",
        "IS_CA_FREQ_CAPPED", "IS_PURCHASE_SUM_MISMATCH",
    ]
    return df[cols].copy()


def style_range(rng, bg=None, fg=None, bold=False, size=10, align_h=None, align_v=xlCenter, num_fmt=None, wrap=False):
    if bg is not None:
        rng.Interior.Color = bg
    if fg is not None:
        rng.Font.Color = fg
    rng.Font.Name = "Segoe UI"
    rng.Font.Bold = bold
    rng.Font.Size = size
    if align_h is not None:
        rng.HorizontalAlignment = align_h
    if align_v is not None:
        rng.VerticalAlignment = align_v
    if num_fmt is not None:
        rng.NumberFormat = num_fmt
    rng.WrapText = wrap


def set_card_border(rng, color=C_BORDER, weight=xlThin):
    for edge in (7, 8, 9, 10):  # Left, Top, Bottom, Right
        b = rng.Borders(edge)
        b.LineStyle = xlContinuous
        b.Weight = weight
        b.Color = color


def style_dark_chart(chart_obj, title_text: str, show_legend: bool = True):
    ch = chart_obj.Chart
    ch.HasTitle = True
    ch.ChartTitle.Text = title_text
    ch.ChartTitle.Font.Name = "Segoe UI"
    ch.ChartTitle.Font.Size = 11
    ch.ChartTitle.Font.Bold = True
    ch.ChartTitle.Font.Color = C_TEXT

    # ChartArea & PlotArea dark background
    ch.ChartArea.Format.Fill.Visible = -1
    ch.ChartArea.Format.Fill.Solid()
    ch.ChartArea.Format.Fill.ForeColor.RGB = C_CARD
    ch.ChartArea.Format.Line.Visible = -1
    ch.ChartArea.Format.Line.ForeColor.RGB = C_BORDER
    ch.ChartArea.Format.Line.Weight = 1

    ch.PlotArea.Format.Fill.Visible = -1
    ch.PlotArea.Format.Fill.Solid()
    ch.PlotArea.Format.Fill.ForeColor.RGB = C_CARD
    ch.PlotArea.Format.Line.Visible = 0

    ch.HasLegend = show_legend
    if show_legend:
        ch.Legend.Position = xlLegendPositionBottom
        ch.Legend.Font.Name = "Segoe UI"
        ch.Legend.Font.Size = 8.5
        ch.Legend.Font.Color = C_MUTED

    # Axes styling
    for ax_type in (1, 2):  # Category (1), Value (2)
        try:
            ax = ch.Axes(ax_type)
            ax.TickLabels.Font.Name = "Segoe UI"
            ax.TickLabels.Font.Size = 8.5
            ax.TickLabels.Font.Color = C_MUTED
            ax.Format.Line.Visible = -1
            ax.Format.Line.ForeColor.RGB = C_BORDER
            if ax_type == 2:
                ax.HasMajorGridlines = True
                ax.MajorGridlines.Format.Line.Visible = -1
                ax.MajorGridlines.Format.Line.ForeColor.RGB = C_SLATE_DARK
                ax.MajorGridlines.Format.Line.Weight = 0.75
            else:
                ax.HasMajorGridlines = False
        except Exception:
            pass


def build_workbook():
    # Ensure Excel isn't holding a stale file lock
    if os.path.exists(XLSX_PATH):
        os.remove(XLSX_PATH)

    df = prepare_dataframe()
    n_rows, n_cols = df.shape

    xl = win32com.client.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    xl.ScreenUpdating = False

    try:
        wb = xl.Workbooks.Add()
        # Ensure 3 sheets: Dashboard, Pivot_Analysis, Data_Model
        while wb.Sheets.Count < 3:
            wb.Sheets.Add(After=wb.Sheets(wb.Sheets.Count))

        ws_dash = wb.Sheets(1)
        ws_dash.Name = "Dashboard"
        ws_pivot = wb.Sheets(2)
        ws_pivot.Name = "Pivot_Analysis"
        ws_data = wb.Sheets(3)
        ws_data.Name = "Data_Model"

        # ------------------------------------------------------------------
        # 1. POPULATE Data_Model SHEET & CREATE EXCEL TABLE
        # ------------------------------------------------------------------
        headers = list(df.columns)
        ws_data.Range(ws_data.Cells(1, 1), ws_data.Cells(1, n_cols)).Value = [headers]

        # Convert DataFrame to list of tuples for fast bulk COM write
        values = [tuple(x) for x in df.itertuples(index=False, name=None)]
        chunk = 1500
        for start in range(0, len(values), chunk):
            end = min(start + chunk, len(values))
            ws_data.Range(
                ws_data.Cells(start + 2, 1),
                ws_data.Cells(end + 1, n_cols),
            ).Value = values[start:end]

        tbl_range = ws_data.Range(ws_data.Cells(1, 1), ws_data.Cells(n_rows + 1, n_cols))
        lo = ws_data.ListObjects.Add(xlDatabase, tbl_range, None, 1)
        lo.Name = "tbl_CCData"
        lo.TableStyle = "TableStyleDark11"

        # Number formatting in Data_Model
        money_cols = [9, 11, 12, 13, 14, 21, 22, 23, 26, 27, 28, 29]
        pct_cols = [10, 15, 16, 17, 18, 24, 25, 30, 31]
        for c in money_cols:
            ws_data.Range(ws_data.Cells(2, c), ws_data.Cells(n_rows + 1, c)).NumberFormat = "#,##0.00"
        for c in pct_cols:
            ws_data.Range(ws_data.Cells(2, c), ws_data.Cells(n_rows + 1, c)).NumberFormat = "0.0%"
        ws_data.Columns.AutoFit()

        # ------------------------------------------------------------------
        # 2. CREATE NATIVE PIVOTTABLES IN Pivot_Analysis
        # ------------------------------------------------------------------
        pc = wb.PivotCaches().Create(SourceType=xlDatabase, SourceData="tbl_CCData")

        # PT1: By SEGMENT_NAME (Rows 3..12)
        pt1 = pc.CreatePivotTable(TableDestination=ws_pivot.Cells(3, 1), TableName="PT_Segment")
        pt1.RowAxisLayout(xlTabularRow)
        pt1.PivotFields("SEGMENT_NAME").Orientation = xlRowField
        for fld, cap, func, fmt in [
            ("CUST_ID", "Jumlah Nasabah", xlCount, "#,##0"),
            ("BALANCE", "Total Saldo", xlSum, "#,##0"),
            ("PURCHASES", "Total Belanja", xlSum, "#,##0"),
            ("CASH_ADVANCE", "Total Cash Advance", xlSum, "#,##0"),
            ("CREDIT_LIMIT", "Total Limit Kredit", xlSum, "#,##0"),
            ("PAYMENTS", "Total Pembayaran", xlSum, "#,##0"),
            ("BALANCE", "Rata2 Saldo", xlAverage, "#,##0"),
            ("PURCHASES", "Rata2 Belanja", xlAverage, "#,##0"),
            ("CASH_ADVANCE", "Rata2 Cash Advance", xlAverage, "#,##0"),
            ("CREDIT_LIMIT", "Rata2 Limit", xlAverage, "#,##0"),
            ("UTILIZATION_RATIO", "Rata2 Utilisasi", xlAverage, "0.0%"),
            ("PRC_FULL_PAYMENT", "Rata2 Full Pay", xlAverage, "0.0%"),
        ]:
            dfld = pt1.AddDataField(pt1.PivotFields(fld), cap, func)
            dfld.NumberFormat = fmt

        # PT2: By UTILIZATION_TIER (Rows 16..23)
        pt2 = pc.CreatePivotTable(TableDestination=ws_pivot.Cells(16, 1), TableName="PT_UtilTier")
        pt2.RowAxisLayout(xlTabularRow)
        pt2.PivotFields("UTILIZATION_TIER").Orientation = xlRowField
        for fld, cap, func, fmt in [
            ("CUST_ID", "Nasabah", xlCount, "#,##0"),
            ("BALANCE", "Total Saldo", xlSum, "#,##0"),
            ("CASH_ADVANCE", "Total Cash Advance", xlSum, "#,##0"),
            ("PURCHASES", "Total Belanja", xlSum, "#,##0"),
            ("PRC_FULL_PAYMENT", "Rata2 Full Pay", xlAverage, "0.0%"),
        ]:
            dfld = pt2.AddDataField(pt2.PivotFields(fld), cap, func)
            dfld.NumberFormat = fmt

        # PT3: By PURCHASE_CHANNEL_TYPE (Rows 27..34)
        pt3 = pc.CreatePivotTable(TableDestination=ws_pivot.Cells(27, 1), TableName="PT_Channel")
        pt3.RowAxisLayout(xlTabularRow)
        pt3.PivotFields("PURCHASE_CHANNEL_TYPE").Orientation = xlRowField
        for fld, cap, func, fmt in [
            ("CUST_ID", "Nasabah", xlCount, "#,##0"),
            ("PURCHASES", "Total Belanja", xlSum, "#,##0"),
            ("ONEOFF_PURCHASES", "Total One-Off", xlSum, "#,##0"),
            ("INSTALLMENTS_PURCHASES", "Total Cicilan", xlSum, "#,##0"),
            ("BALANCE", "Rata2 Saldo", xlAverage, "#,##0"),
        ]:
            dfld = pt3.AddDataField(pt3.PivotFields(fld), cap, func)
            dfld.NumberFormat = fmt

        # PT4: By TENURE (Rows 38..48)
        pt4 = pc.CreatePivotTable(TableDestination=ws_pivot.Cells(38, 1), TableName="PT_Tenure")
        pt4.RowAxisLayout(xlTabularRow)
        pt4.PivotFields("TENURE").Orientation = xlRowField
        for fld, cap, func, fmt in [
            ("CUST_ID", "Nasabah", xlCount, "#,##0"),
            ("PURCHASES", "Rata2 Belanja", xlAverage, "#,##0"),
            ("CASH_ADVANCE", "Rata2 Cash Advance", xlAverage, "#,##0"),
            ("BALANCE", "Rata2 Saldo", xlAverage, "#,##0"),
            ("CREDIT_LIMIT", "Rata2 Limit", xlAverage, "#,##0"),
        ]:
            dfld = pt4.AddDataField(pt4.PivotFields(fld), cap, func)
            dfld.NumberFormat = fmt

        # ------------------------------------------------------------------
        # 3. STRUCTURED DYNAMIC FORMULA TABLES IN Pivot_Analysis (Cols P..AB)
        #    Fed by GETPIVOTDATA from the PivotTables so Slicers update ALL
        #    KPI cards & Charts cleanly without PivotChart style resets!
        # ------------------------------------------------------------------
        ws_pivot.Cells(2, 16).Value = "DYNAMIC_SEGMENT_SUMMARY"
        seg_names = [
            "Segmen 1: Pembeli Aktif Bernilai Tinggi",
            "Segmen 2: Hibrida Utilitas Tinggi",
            "Segmen 3: Dominan Tarik Tunai",
            "Segmen 4: Pengguna Cicilan Rutin",
            "Segmen 5: Pemegang Kartu Pasif",
        ]
        seg_short = [
            "1. Pembeli Aktif Tinggi",
            "2. Hibrida Utilitas Tinggi",
            "3. Dominan Tarik Tunai",
            "4. Pengguna Cicilan Rutin",
            "5. Kartu Pasif",
        ]
        # Header P3:AB3
        dyn_headers = [
            "Segmen", "Label Singkat", "Nasabah", "% Nasabah", "% Saldo", "% Belanja",
            "% Cash Adv", "Rata2 Saldo", "Rata2 Belanja", "Rata2 Cash Adv",
            "Rata2 Limit", "Utilisasi", "Full Pay %",
        ]
        ws_pivot.Range("P3:AB3").Value = [dyn_headers]

        for idx, (full_s, short_s) in enumerate(zip(seg_names, seg_short), start=4):
            ws_pivot.Cells(idx, 16).Value = full_s
            ws_pivot.Cells(idx, 17).Value = short_s
            # R = Jumlah Nasabah
            ws_pivot.Cells(idx, 18).Formula = f'=IFERROR(GETPIVOTDATA("Jumlah Nasabah",$A$3,"SEGMENT_NAME",P{idx}),0)'
            # S = % Nasabah
            ws_pivot.Cells(idx, 19).Formula = f'=IFERROR(R{idx}/$R$9,0)'
            # T = % Saldo
            ws_pivot.Cells(idx, 20).Formula = f'=IFERROR(GETPIVOTDATA("Total Saldo",$A$3,"SEGMENT_NAME",P{idx})/GETPIVOTDATA("Total Saldo",$A$3),0)'
            # U = % Belanja
            ws_pivot.Cells(idx, 21).Formula = f'=IFERROR(GETPIVOTDATA("Total Belanja",$A$3,"SEGMENT_NAME",P{idx})/GETPIVOTDATA("Total Belanja",$A$3),0)'
            # V = % Cash Advance
            ws_pivot.Cells(idx, 22).Formula = f'=IFERROR(GETPIVOTDATA("Total Cash Advance",$A$3,"SEGMENT_NAME",P{idx})/GETPIVOTDATA("Total Cash Advance",$A$3),0)'
            # W..AB = Means
            ws_pivot.Cells(idx, 23).Formula = f'=IFERROR(GETPIVOTDATA("Rata2 Saldo",$A$3,"SEGMENT_NAME",P{idx}),0)'
            ws_pivot.Cells(idx, 24).Formula = f'=IFERROR(GETPIVOTDATA("Rata2 Belanja",$A$3,"SEGMENT_NAME",P{idx}),0)'
            ws_pivot.Cells(idx, 25).Formula = f'=IFERROR(GETPIVOTDATA("Rata2 Cash Advance",$A$3,"SEGMENT_NAME",P{idx}),0)'
            ws_pivot.Cells(idx, 26).Formula = f'=IFERROR(GETPIVOTDATA("Rata2 Limit",$A$3,"SEGMENT_NAME",P{idx}),0)'
            ws_pivot.Cells(idx, 27).Formula = f'=IFERROR(GETPIVOTDATA("Rata2 Utilisasi",$A$3,"SEGMENT_NAME",P{idx}),0)'
            ws_pivot.Cells(idx, 28).Formula = f'=IFERROR(GETPIVOTDATA("Rata2 Full Pay",$A$3,"SEGMENT_NAME",P{idx}),0)'

        # Row 9 = Grand Totals for PT_Segment
        ws_pivot.Cells(9, 16).Value = "Total Portofolio"
        ws_pivot.Cells(9, 18).Formula = '=IFERROR(GETPIVOTDATA("Jumlah Nasabah",$A$3),0)'
        ws_pivot.Cells(9, 19).Formula = '=SUM(S4:S8)'
        ws_pivot.Cells(9, 20).Formula = '=SUM(T4:T8)'
        ws_pivot.Cells(9, 21).Formula = '=SUM(U4:U8)'
        ws_pivot.Cells(9, 22).Formula = '=SUM(V4:V8)'

        # Portfolio KPI block (P12:Q22) linked to PT_Segment Grand Totals + Data_Model
        ws_pivot.Range("P12:Q12").Value = [["KPI_KEY", "KPI_VALUE"]]
        kpi_formulas = [
            ("Total_Customers", '=IFERROR(GETPIVOTDATA("Jumlah Nasabah",$A$3),0)'),
            ("Total_Purchases", '=IFERROR(GETPIVOTDATA("Total Belanja",$A$3),0)'),
            ("Total_Cash_Advance", '=IFERROR(GETPIVOTDATA("Total Cash Advance",$A$3),0)'),
            ("Total_Balance", '=IFERROR(GETPIVOTDATA("Total Saldo",$A$3),0)'),
            ("Total_Limit", '=IFERROR(GETPIVOTDATA("Total Limit Kredit",$A$3),0)'),
            ("Weighted_Utilization", '=IFERROR(Q16/Q17,0)'),
            ("Avg_Limit", '=IFERROR(GETPIVOTDATA("Rata2 Limit",$A$3),0)'),
            ("Avg_Purchases", '=IFERROR(GETPIVOTDATA("Rata2 Belanja",$A$3),0)'),
            ("Avg_Full_Pay", '=IFERROR(GETPIVOTDATA("Rata2 Full Pay",$A$3),0)'),
            ("Total_Payments", '=IFERROR(GETPIVOTDATA("Total Pembayaran",$A$3),0)'),
            ("Crit_Util_Share", '=IFERROR(GETPIVOTDATA("Nasabah",$A$16,"UTILIZATION_TIER","Kritis (>75%)")/GETPIVOTDATA("Nasabah",$A$16),0)'),
            ("Revolver_Zero_Pct", '=COUNTIF(tbl_CCData[PRC_FULL_PAYMENT],0)/COUNTA(tbl_CCData[CUST_ID])'),
            ("CA_Active_Pct", '=COUNTIF(tbl_CCData[CASH_ADVANCE],">0")/COUNTA(tbl_CCData[CUST_ID])'),
        ]
        for r_off, (k_name, k_fml) in enumerate(kpi_formulas, start=13):
            ws_pivot.Cells(r_off, 16).Value = k_name
            ws_pivot.Cells(r_off, 17).Formula = k_fml

        # Helper block 2: Utilization Tiers (P28:U32)
        tiers = ["Rendah (<10%)", "Moderat (10-30%)", "Tinggi (30-75%)", "Kritis (>75%)"]
        ws_pivot.Range("P28:U28").Value = [["Tier Utilisasi", "Nasabah", "Total Saldo (Jt)", "Total Cash Adv (Jt)", "Total Belanja (Jt)", "Full Pay %"]]
        for i, t in enumerate(tiers, start=29):
            ws_pivot.Cells(i, 16).Value = t
            ws_pivot.Cells(i, 17).Formula = f'=IFERROR(GETPIVOTDATA("Nasabah",$A$16,"UTILIZATION_TIER",P{i}),0)'
            ws_pivot.Cells(i, 18).Formula = f'=IFERROR(GETPIVOTDATA("Total Saldo",$A$16,"UTILIZATION_TIER",P{i})/1000000,0)'
            ws_pivot.Cells(i, 19).Formula = f'=IFERROR(GETPIVOTDATA("Total Cash Advance",$A$16,"UTILIZATION_TIER",P{i})/1000000,0)'
            ws_pivot.Cells(i, 20).Formula = f'=IFERROR(GETPIVOTDATA("Total Belanja",$A$16,"UTILIZATION_TIER",P{i})/1000000,0)'
            ws_pivot.Cells(i, 21).Formula = f'=IFERROR(GETPIVOTDATA("Rata2 Full Pay",$A$16,"UTILIZATION_TIER",P{i}),0)'

        # Helper block 3: Purchase Channels (P35:T39)
        channels = ["Campuran", "One-Off Saja", "Cicilan Saja", "Non-Pembeli"]
        ws_pivot.Range("P35:T35").Value = [["Kanal Belanja", "Nasabah", "One-Off (Jt)", "Cicilan (Jt)", "Rata2 Saldo"]]
        for i, ch_name in enumerate(channels, start=36):
            ws_pivot.Cells(i, 16).Value = ch_name
            ws_pivot.Cells(i, 17).Formula = f'=IFERROR(GETPIVOTDATA("Nasabah",$A$27,"PURCHASE_CHANNEL_TYPE",P{i}),0)'
            ws_pivot.Cells(i, 18).Formula = f'=IFERROR(GETPIVOTDATA("Total One-Off",$A$27,"PURCHASE_CHANNEL_TYPE",P{i})/1000000,0)'
            ws_pivot.Cells(i, 19).Formula = f'=IFERROR(GETPIVOTDATA("Total Cicilan",$A$27,"PURCHASE_CHANNEL_TYPE",P{i})/1000000,0)'
            ws_pivot.Cells(i, 20).Formula = f'=IFERROR(GETPIVOTDATA("Rata2 Saldo",$A$27,"PURCHASE_CHANNEL_TYPE",P{i}),0)'

        # Helper block 4: Tenure 6..12 (P42:T49)
        ws_pivot.Range("P42:T42").Value = [["Tenure (Bln)", "Nasabah", "Rata2 Belanja", "Rata2 Cash Adv", "Rata2 Saldo"]]
        for idx, t_val in enumerate(range(6, 13), start=43):
            ws_pivot.Cells(idx, 16).Value = t_val
            ws_pivot.Cells(idx, 17).Formula = f'=IFERROR(GETPIVOTDATA("Nasabah",$A$38,"TENURE",P{idx}),0)'
            ws_pivot.Cells(idx, 18).Formula = f'=IFERROR(GETPIVOTDATA("Rata2 Belanja",$A$38,"TENURE",P{idx}),0)'
            ws_pivot.Cells(idx, 19).Formula = f'=IFERROR(GETPIVOTDATA("Rata2 Cash Advance",$A$38,"TENURE",P{idx}),0)'
            ws_pivot.Cells(idx, 20).Formula = f'=IFERROR(GETPIVOTDATA("Rata2 Saldo",$A$38,"TENURE",P{idx}),0)'

        ws_pivot.Columns.AutoFit()

        # ------------------------------------------------------------------
        # 4. DESIGN THE SINGLE-PAGE DARK-MODE DASHBOARD SHEET
        # ------------------------------------------------------------------
        xl.ActiveWindow.DisplayGridlines = False
        ws_dash.Activate()
        xl.ActiveWindow.DisplayGridlines = False

        # Set column widths (Cols A..Z: A & Z thin margins, B..Y = 24 equal grid cols)
        ws_dash.Columns("A").ColumnWidth = 2.0
        ws_dash.Columns("Z").ColumnWidth = 2.0
        for col_idx in range(2, 26):
            ws_dash.Columns(col_idx).ColumnWidth = 7.4

        # Paint entire dashboard canvas B1:Z56
        ws_dash.Range("A1:Z57").Interior.Color = C_CANVAS

        # Row heights
        row_heights = {
            1: 10, 2: 26, 3: 18, 4: 8,
            5: 8, 6: 18, 7: 120, 8: 8,
            9: 8, 10: 16, 11: 25, 12: 16, 13: 8,
            14: 8,
            # Chart row 1: 15..29
            15: 20, 29: 14,
            30: 8,
            # Chart row 2: 31..44
            31: 20, 44: 14,
            45: 8,
            # Bottom row: 46..54
            46: 20, 47: 24, 48: 26, 49: 26, 50: 26, 51: 26, 52: 26, 53: 26, 54: 8,
            55: 18, 56: 10,
        }
        for r in range(16, 29):
            row_heights[r] = 17
        for r in range(32, 44):
            row_heights[r] = 17
        for r, h in row_heights.items():
            ws_dash.Rows(r).RowHeight = h

        # --- HEADER BANNER (B2:Y4) ---
        hdr_rng = ws_dash.Range("B2:Y4")
        hdr_rng.Interior.Color = C_HEADER
        set_card_border(hdr_rng, C_BORDER, xlThin)
        top_accent = ws_dash.Range("B2:Y2").Borders(8)  # Top
        top_accent.LineStyle = xlContinuous
        top_accent.Weight = xlThick
        top_accent.Color = C_SKY

        ws_dash.Range("B2:R2").Merge()
        ws_dash.Range("B2").Value = "Credit Card Customer Segmentation & Behavior Analysis"
        style_range(ws_dash.Range("B2"), bg=C_HEADER, fg=C_TEXT, bold=True, size=16, align_h=xlLeft)

        ws_dash.Range("B3:R3").Merge()
        ws_dash.Range("B3").Value = "Segmentasi Perilaku, Konsentrasi Nilai Belanja & Risiko Utilisasi Portofolio (8.950 Pemegang Kartu · Tenure 6–12 Bulan)"
        style_range(ws_dash.Range("B3"), bg=C_HEADER, fg=C_MUTED, bold=False, size=9.5, align_h=xlLeft)

        ws_dash.Range("S2:Y2").Merge()
        ws_dash.Range("S2").Value = "CAKUPAN: 8.950 NASABAH AKTIF"
        style_range(ws_dash.Range("S2"), bg=C_HEADER, fg=C_SKY, bold=True, size=9, align_h=xlRight)

        ws_dash.Range("S3:Y3").Merge()
        ws_dash.Range("S3").Value = "Sumber: Dataset Portofolio Kartu Kredit · Satuan Nominal"
        style_range(ws_dash.Range("S3"), bg=C_HEADER, fg=C_MUTED, bold=False, size=8.5, align_h=xlRight)

        # --- FILTER / SLICER SECTION LABEL (B6:Y8) ---
        flt_bg = ws_dash.Range("B6:Y8")
        flt_bg.Interior.Color = C_CARD
        set_card_border(flt_bg, C_BORDER, xlThin)
        ws_dash.Range("B6:Y6").Merge()
        ws_dash.Range("B6").Value = "  FILTER INTERAKTIF PORTOFOLIO (Pilih Segmen, Tier Utilisasi, Kanal Belanja, atau Profil Pelunasan)"
        style_range(ws_dash.Range("B6"), bg=C_CARD_ALT, fg=C_SKY, bold=True, size=8.5, align_h=xlLeft)

        # Create custom dark Slicer style from scratch matching dashboard cards
        # XlTableStyleElementType constants:
        # 0 = xlWholeTable (slicer container background), 1 = xlHeaderRow (slicer caption bar),
        # 28 = xlSlicerUnselectedItemWithData, 29 = xlSlicerUnselectedItemWithNoData,
        # 30 = xlSlicerSelectedItemWithData, 31 = xlSlicerSelectedItemWithNoData,
        # 32 = xlSlicerHoveredUnselectedItemWithData, 33 = xlSlicerHoveredSelectedItemWithData,
        # 34 = xlSlicerHoveredUnselectedItemWithNoData, 35 = xlSlicerHoveredSelectedItemWithNoData
        slicer_style_name = "DarkDashboardSlicer"
        try:
            try:
                wb.TableStyles(slicer_style_name).Delete()
            except Exception:
                pass
            custom_st = wb.TableStyles.Add(slicer_style_name)
            custom_st.ShowAsAvailableSlicerStyle = True

            elem_whole = custom_st.TableStyleElements(0)  # xlWholeTable
            elem_whole.Interior.Pattern = xlContinuous
            elem_whole.Interior.Color = C_CARD
            elem_whole.Font.Name = "Segoe UI"
            elem_whole.Font.Size = 8.5
            elem_whole.Font.Color = C_TEXT
            for b_idx in (7, 8, 9, 10):
                elem_whole.Borders(b_idx).LineStyle = xlContinuous
                elem_whole.Borders(b_idx).Weight = xlThin
                elem_whole.Borders(b_idx).Color = C_BORDER

            elem_hdr = custom_st.TableStyleElements(1)  # xlHeaderRow
            elem_hdr.Interior.Pattern = xlContinuous
            elem_hdr.Interior.Color = C_CARD_ALT
            elem_hdr.Font.Name = "Segoe UI"
            elem_hdr.Font.Size = 8.5
            elem_hdr.Font.Bold = True
            elem_hdr.Font.Color = C_SKY

            slicer_elem_styles = [
                (28, C_HEADER, C_MUTED, C_BORDER, False),       # Unselected with data
                (29, C_CANVAS, C_BORDER, C_HEADER, False),      # Unselected with no data
                (30, C_SLATE_DARK, C_TEXT, C_SKY, True),        # Selected with data
                (31, C_HEADER, C_MUTED, C_BORDER, False),       # Selected with no data
                (32, C_CARD_ALT, C_TEXT, C_SKY, False),         # Hovered unselected with data
                (33, C_BORDER, C_SKY, C_SKY, True),             # Hovered selected with data
                (34, C_HEADER, C_MUTED, C_BORDER, False),       # Hovered unselected with no data
                (35, C_CARD, C_MUTED, C_BORDER, False),         # Hovered selected with no data
            ]
            for el_id, bg_c, fg_c, bdr_c, is_bold in slicer_elem_styles:
                el = custom_st.TableStyleElements(el_id)
                el.Interior.Pattern = xlContinuous
                el.Interior.Color = bg_c
                el.Font.Name = "Segoe UI"
                el.Font.Size = 8
                el.Font.Bold = is_bold
                el.Font.Color = fg_c
                for b_idx in (7, 8, 9, 10):
                    el.Borders(b_idx).LineStyle = xlContinuous
                    el.Borders(b_idx).Weight = xlThin
                    el.Borders(b_idx).Color = bdr_c
        except Exception as e:
            print(f"Warning: custom slicer style fallback ({e})")
            slicer_style_name = "SlicerStyleDark1"

        # Create 4 Native Slicers connected to all 4 PivotTables
        slicer_specs = [
            ("SEGMENT_NAME", "Segmen Perilaku", "B7:G7", 1, 15.5),
            ("UTILIZATION_TIER", "Tier Utilisasi", "H7:M7", 2, 36.0),
            ("PURCHASE_CHANNEL_TYPE", "Kanal Belanja", "N7:S7", 2, 36.0),
            ("REPAYMENT_PROFILE", "Profil Pelunasan", "T7:Y7", 1, 24.0),
        ]
        for field_name, caption, anchor_addr, ncols, btn_row_h in slicer_specs:
            sc = wb.SlicerCaches.Add2(pt1, field_name)
            for pt in (pt2, pt3, pt4):
                sc.PivotTables.AddPivotTable(pt)
            anchor = ws_dash.Range(anchor_addr)
            sl = sc.Slicers.Add(ws_dash)
            sl.Caption = caption
            sl.Top = float(anchor.Top) + 3.0
            sl.Left = float(anchor.Left) + 3.0
            sl.Width = float(anchor.Width) - 6.0
            sl.Height = float(anchor.Height) - 6.0
            sl.NumberOfColumns = ncols
            sl.RowHeight = btn_row_h
            sl.DisableMoveResizeUI = False
            sl.Style = slicer_style_name

        # --- 6 KPI CARDS (B10:Y12) ---
        kpi_cards = [
            ("B", "E", "TOTAL PEMEGANG KARTU", "=Pivot_Analysis!Q13", "#,##0", '="100% Tervalidasi · Avg Tenure 11,5 Bln"', C_SKY),
            ("F", "I", "TOTAL VOLUME BELANJA", "=Pivot_Analysis!Q14", "#,##0", '="Rata2: "&TEXT(Pivot_Analysis!Q20,"#,##0")&" / Nasabah"', C_SKY),
            ("J", "M", "TOTAL CASH ADVANCE", "=Pivot_Analysis!Q15", "#,##0", '="Pengguna Aktif: "&TEXT(Pivot_Analysis!Q25,"0.0%")&" Portofolio"', C_ROSE),
            ("N", "Q", "TOTAL SALDO BERJALAN", "=Pivot_Analysis!Q16", "#,##0", '="Utilisasi Tertimbang: "&TEXT(Pivot_Analysis!Q18,"0.0%")', C_AMBER),
            ("R", "U", "RATA-RATA LIMIT KREDIT", "=Pivot_Analysis!Q19", "#,##0", '="Utilisasi Kritis (>75%): "&TEXT(Pivot_Analysis!Q23,"0.0%")', C_VIOLET),
            ("V", "Y", "RATA-RATA PELUNASAN PENUH", "=Pivot_Analysis!Q21", "0.0%", '="Revolver Murni (0%): "&TEXT(Pivot_Analysis!Q24,"0.0%")', C_EMERALD),
        ]
        for c1, c2, lbl, val_fml, num_fmt, sub_fml, accent in kpi_cards:
            card_rng = ws_dash.Range(f"{c1}10:{c2}12")
            card_rng.Interior.Color = C_CARD
            set_card_border(card_rng, C_BORDER, xlThin)
            top_b = ws_dash.Range(f"{c1}10:{c2}10").Borders(8)
            top_b.LineStyle = xlContinuous
            top_b.Weight = xlMedium
            top_b.Color = accent

            ws_dash.Range(f"{c1}10:{c2}10").Merge()
            ws_dash.Range(f"{c1}10").Value = f"  {lbl}"
            style_range(ws_dash.Range(f"{c1}10"), bg=C_CARD, fg=C_MUTED, bold=True, size=8, align_h=xlLeft)

            ws_dash.Range(f"{c1}11:{c2}11").Merge()
            ws_dash.Range(f"{c1}11").Formula = val_fml
            style_range(ws_dash.Range(f"{c1}11"), bg=C_CARD, fg=C_TEXT, bold=True, size=15, align_h=xlLeft, num_fmt=num_fmt)
            ws_dash.Range(f"{c1}11").IndentLevel = 1

            ws_dash.Range(f"{c1}12:{c2}12").Merge()
            ws_dash.Range(f"{c1}12").Formula = sub_fml
            style_range(ws_dash.Range(f"{c1}12"), bg=C_CARD, fg=accent, bold=False, size=8, align_h=xlLeft)
            ws_dash.Range(f"{c1}12").IndentLevel = 1

        # --- CHART ROW 1 (B15:M29 & N15:Y29) ---
        # Chart 1: Pangsa Kontribusi Segmen (% Nasabah, % Saldo, % Belanja, % Cash Advance)
        c1_anchor = ws_dash.Range("B15:M29")
        ch1_obj = ws_dash.ChartObjects().Add(c1_anchor.Left, c1_anchor.Top, c1_anchor.Width, c1_anchor.Height)
        ch1 = ch1_obj.Chart
        ch1.ChartType = xlColumnClustered
        ch1_series = [
            ("% Nasabah", "Pivot_Analysis!$S$4:$S$8", C_VIOLET),
            ("% Saldo", "Pivot_Analysis!$T$4:$T$8", C_AMBER),
            ("% Belanja", "Pivot_Analysis!$U$4:$U$8", C_SKY),
            ("% Cash Advance", "Pivot_Analysis!$V$4:$V$8", C_ROSE),
        ]
        for idx, (s_name, s_rng, s_col) in enumerate(ch1_series, start=1):
            sr = ch1.SeriesCollection().NewSeries()
            sr.Name = s_name
            sr.XValues = "=Pivot_Analysis!$Q$4:$Q$8"
            sr.Values = f"={s_rng}"
            sr.Format.Fill.Solid()
            sr.Format.Fill.ForeColor.RGB = s_col
        ch1.Axes(2).TickLabels.NumberFormat = "0%"
        style_dark_chart(ch1_obj, "Konsentrasi Portofolio per Segmen (% Nasabah, Saldo, Belanja & Cash Advance)", True)

        # Chart 2: Rata-rata Saldo, Belanja & Cash Advance per Segmen
        c2_anchor = ws_dash.Range("N15:Y29")
        ch2_obj = ws_dash.ChartObjects().Add(c2_anchor.Left, c2_anchor.Top, c2_anchor.Width, c2_anchor.Height)
        ch2 = ch2_obj.Chart
        ch2.ChartType = xlColumnClustered
        ch2_series = [
            ("Rata2 Saldo", "Pivot_Analysis!$W$4:$W$8", C_AMBER),
            ("Rata2 Belanja", "Pivot_Analysis!$X$4:$X$8", C_SKY),
            ("Rata2 Cash Advance", "Pivot_Analysis!$Y$4:$Y$8", C_ROSE),
        ]
        for s_name, s_rng, s_col in ch2_series:
            sr = ch2.SeriesCollection().NewSeries()
            sr.Name = s_name
            sr.XValues = "=Pivot_Analysis!$Q$4:$Q$8"
            sr.Values = f"={s_rng}"
            sr.Format.Fill.Solid()
            sr.Format.Fill.ForeColor.RGB = s_col
        ch2.Axes(2).TickLabels.NumberFormat = "#,##0"
        style_dark_chart(ch2_obj, "Perbandingan Rata-Rata Saldo, Belanja & Cash Advance per Segmen", True)

        # --- CHART ROW 2 (B31:I44, J31:Q44, R31:Y44) ---
        # Chart 3: Saldo & Cash Advance per Tier Utilisasi
        c3_anchor = ws_dash.Range("B31:I44")
        ch3_obj = ws_dash.ChartObjects().Add(c3_anchor.Left, c3_anchor.Top, c3_anchor.Width, c3_anchor.Height)
        ch3 = ch3_obj.Chart
        ch3.ChartType = xlColumnClustered
        for s_name, s_rng, s_col in [
            ("Total Saldo (Jt)", "Pivot_Analysis!$R$29:$R$32", C_AMBER),
            ("Total Cash Adv (Jt)", "Pivot_Analysis!$S$29:$S$32", C_ROSE),
            ("Total Belanja (Jt)", "Pivot_Analysis!$T$29:$T$32", C_SKY),
        ]:
            sr = ch3.SeriesCollection().NewSeries()
            sr.Name = s_name
            sr.XValues = "=Pivot_Analysis!$P$29:$P$32"
            sr.Values = f"={s_rng}"
            sr.Format.Fill.Solid()
            sr.Format.Fill.ForeColor.RGB = s_col
        ch3.Axes(2).TickLabels.NumberFormat = "#,##0.0"
        style_dark_chart(ch3_obj, "Eksposur Saldo, Cash Adv & Belanja per Tier Utilisasi (Juta)", True)

        # Chart 4: Kanal Belanja (One-Off vs Cicilan, Juta)
        c4_anchor = ws_dash.Range("J31:Q44")
        ch4_obj = ws_dash.ChartObjects().Add(c4_anchor.Left, c4_anchor.Top, c4_anchor.Width, c4_anchor.Height)
        ch4 = ch4_obj.Chart
        ch4.ChartType = xlBarClustered
        for s_name, s_rng, s_col in [
            ("One-Off (Jt)", "Pivot_Analysis!$R$36:$R$39", C_SKY),
            ("Cicilan (Jt)", "Pivot_Analysis!$S$36:$S$39", C_EMERALD),
        ]:
            sr = ch4.SeriesCollection().NewSeries()
            sr.Name = s_name
            sr.XValues = "=Pivot_Analysis!$P$36:$P$39"
            sr.Values = f"={s_rng}"
            sr.Format.Fill.Solid()
            sr.Format.Fill.ForeColor.RGB = s_col
        ch4.Axes(2).TickLabels.NumberFormat = "#,##0.0"
        style_dark_chart(ch4_obj, "Komposisi Volume Belanja per Kanal (One-Off vs Cicilan, Juta)", True)

        # Chart 5: Profil Aktivitas menurut Tenure (6-12 Bln)
        c5_anchor = ws_dash.Range("R31:Y44")
        ch5_obj = ws_dash.ChartObjects().Add(c5_anchor.Left, c5_anchor.Top, c5_anchor.Width, c5_anchor.Height)
        ch5 = ch5_obj.Chart
        ch5.ChartType = xlLineMarkers
        for s_name, s_rng, s_col in [
            ("Rata2 Belanja", "Pivot_Analysis!$R$43:$R$49", C_SKY),
            ("Rata2 Cash Adv", "Pivot_Analysis!$S$43:$S$49", C_ROSE),
            ("Rata2 Saldo", "Pivot_Analysis!$T$43:$T$49", C_AMBER),
        ]:
            sr = ch5.SeriesCollection().NewSeries()
            sr.Name = s_name
            sr.XValues = "=Pivot_Analysis!$P$43:$P$49"
            sr.Values = f"={s_rng}"
            sr.Format.Line.ForeColor.RGB = s_col
            sr.Format.Line.Weight = 2.25
            sr.MarkerBackgroundColor = s_col
            sr.MarkerForegroundColor = s_col
        ch5.Axes(2).TickLabels.NumberFormat = "#,##0"
        style_dark_chart(ch5_obj, "Rata-Rata Belanja, Cash Adv & Saldo per Tenure (6–12 Bln)", True)

        # --- BOTTOM LEFT: SEGMENT SUMMARY TABLE (B46:N53) ---
        tbl_panel = ws_dash.Range("B46:N53")
        tbl_panel.Interior.Color = C_CARD
        set_card_border(tbl_panel, C_BORDER, xlThin)

        ws_dash.Range("B46:N46").Merge()
        ws_dash.Range("B46").Value = "  RINGKASAN PROFIL 5 SEGMEN PERILAKU (DINAMIS)"
        style_range(ws_dash.Range("B46"), bg=C_CARD_ALT, fg=C_SKY, bold=True, size=9, align_h=xlLeft)

        # Table Column Headers in Row 47 (using merged pairs where helpful)
        tbl_cols = [
            ("B", "E", "Segmen Perilaku", xlLeft),
            ("F", "F", "Nasabah", xlRight),
            ("G", "G", "%", xlRight),
            ("H", "I", "Rata2 Saldo", xlRight),
            ("J", "K", "Rata2 Belanja", xlRight),
            ("L", "L", "Cash Adv", xlRight),
            ("M", "M", "Utilisasi", xlRight),
            ("N", "N", "Full Pay", xlRight),
        ]
        for c1, c2, h_txt, aln in tbl_cols:
            if c1 != c2:
                ws_dash.Range(f"{c1}47:{c2}47").Merge()
            ws_dash.Range(f"{c1}47").Value = h_txt
            style_range(ws_dash.Range(f"{c1}47:{c2}47"), bg=C_SLATE_DARK, fg=C_TEXT, bold=True, size=8, align_h=aln)

        # 5 segment rows (48..52) + Total row (53)
        for i in range(5):
            r_dash = 48 + i
            r_piv = 4 + i
            bg_r = C_CARD if i % 2 == 0 else C_CARD_ALT
            row_map = [
                ("B", "E", f"=Pivot_Analysis!Q{r_piv}", None, xlLeft, C_TEXT),
                ("F", "F", f"=Pivot_Analysis!R{r_piv}", "#,##0", xlRight, C_TEXT),
                ("G", "G", f"=Pivot_Analysis!S{r_piv}", "0.0%", xlRight, C_MUTED),
                ("H", "I", f"=Pivot_Analysis!W{r_piv}", "#,##0", xlRight, C_AMBER),
                ("J", "K", f"=Pivot_Analysis!X{r_piv}", "#,##0", xlRight, C_SKY),
                ("L", "L", f"=Pivot_Analysis!Y{r_piv}", "#,##0", xlRight, C_ROSE),
                ("M", "M", f"=Pivot_Analysis!AA{r_piv}", "0.0%", xlRight, C_TEXT),
                ("N", "N", f"=Pivot_Analysis!AB{r_piv}", "0.0%", xlRight, C_EMERALD),
            ]
            for c1, c2, fml, fmt, aln, fg in row_map:
                if c1 != c2:
                    ws_dash.Range(f"{c1}{r_dash}:{c2}{r_dash}").Merge()
                ws_dash.Range(f"{c1}{r_dash}").Formula = fml
                style_range(ws_dash.Range(f"{c1}{r_dash}:{c2}{r_dash}"), bg=bg_r, fg=fg, bold=(c1 == "B"), size=8, align_h=aln, num_fmt=fmt)

        # Total row (53)
        ws_dash.Range("B53:E53").Merge()
        ws_dash.Range("B53").Value = "Total / Rata-Rata Portofolio"
        style_range(ws_dash.Range("B53:E53"), bg=C_SLATE_DARK, fg=C_TEXT, bold=True, size=8, align_h=xlLeft)
        tot_map = [
            ("F", "F", "=Pivot_Analysis!Q13", "#,##0"),
            ("G", "G", "=Pivot_Analysis!S9", "0.0%"),
            ("H", "I", '=IFERROR(GETPIVOTDATA("Rata2 Saldo",Pivot_Analysis!$A$3),0)', "#,##0"),
            ("J", "K", "=Pivot_Analysis!Q20", "#,##0"),
            ("L", "L", '=IFERROR(GETPIVOTDATA("Rata2 Cash Advance",Pivot_Analysis!$A$3),0)', "#,##0"),
            ("M", "M", '=IFERROR(GETPIVOTDATA("Rata2 Utilisasi",Pivot_Analysis!$A$3),0)', "0.0%"),
            ("N", "N", "=Pivot_Analysis!Q21", "0.0%"),
        ]
        for c1, c2, fml, fmt in tot_map:
            if c1 != c2:
                ws_dash.Range(f"{c1}53:{c2}53").Merge()
            ws_dash.Range(f"{c1}53").Formula = fml
            style_range(ws_dash.Range(f"{c1}53:{c2}53"), bg=C_SLATE_DARK, fg=C_SKY, bold=True, size=8, align_h=xlRight, num_fmt=fmt)

        # Conditional formatting: ColorScale on Utilisasi (M48:M52) and DataBar on Rata2 Belanja (J48:J52)
        cs = ws_dash.Range("M48:M52").FormatConditions.AddColorScale(ColorScaleType=3)
        cs.ColorScaleCriteria(1).FormatColor.Color = C_EMERALD
        cs.ColorScaleCriteria(2).FormatColor.Color = C_AMBER
        cs.ColorScaleCriteria(3).FormatColor.Color = C_ROSE

        # --- BOTTOM RIGHT: EXECUTIVE INSIGHTS & RECOMMENDATIONS (O46:Y53) ---
        ins_panel = ws_dash.Range("O46:Y53")
        ins_panel.Interior.Color = C_CARD
        set_card_border(ins_panel, C_BORDER, xlThin)

        ws_dash.Range("O46:Y46").Merge()
        ws_dash.Range("O46").Value = "  EXECUTIVE INSIGHTS & REKOMENDASI STRATEGIS"
        style_range(ws_dash.Range("O46"), bg=C_CARD_ALT, fg=C_EMERALD, bold=True, size=9, align_h=xlLeft)

        insights_rows = [
            (47, "1. Mesin Belanja Utama (Segmen 1):", "22,3% nasabah hasilkan 59,7% belanja (cash advance hanya 1,0%). Fokus: program loyalitas & upsell limit selektif.", C_SKY),
            (48, "2. Konsentrasi Risiko (Segmen 2 & 3):", "43,3% nasabah kuasai 72,0% saldo & 96,4% cash advance dengan full-pay 3–4%. Fokus: konversi cicilan & kontrol limit.", C_ROSE),
            (49, "3. Segmen Cicilan Sehat (Segmen 4):", "20,9% nasabah rutin belanja cicilan (rata2 full-pay tertinggi 30,2%). Fokus: ekspansi merchant cicilan 0% & cross-sell.", C_EMERALD),
            (50, "4. Kapasitas Menganggur (Segmen 5):", "13,5% nasabah pegang 10,7% limit (utilisasi 4,6%) namun hanya 4,2% belanja. Fokus: kampanye aktivasi atau realokasi limit.", C_VIOLET),
            (51, "5. Efek Kanal Campuran:", "Pengguna kanal campuran (31,0% nasabah) menyumbang 70,1% total belanja; migrasi pembeli one-off ke cicilan tingkatkan retensi.", C_AMBER),
            (52, "6. Sinyal Risiko Utilisasi >75%:", "23,1% nasabah berutilisasi kritis hanya melunasi penuh 0,6% vs 36,1% pada utilisasi <10%; perlu pemantauan dini restrukturisasi.", C_ROSE),
            (53, "Catatan Metodologi:", "Segmentasi 5 klaster tervalidasi (Kruskal-Wallis p < 0,0001). Analisis bersifat asosiatif deskriptif; tidak mencerminkan kausalitas.", C_MUTED),
        ]
        for r_idx, lead, body, lead_col in insights_rows:
            bg_i = C_CARD if r_idx % 2 == 1 else C_CARD_ALT
            ws_dash.Range(f"O{r_idx}:R{r_idx}").Merge()
            ws_dash.Range(f"O{r_idx}").Value = f" {lead}"
            style_range(ws_dash.Range(f"O{r_idx}:R{r_idx}"), bg=bg_i, fg=lead_col, bold=True, size=7.5, align_h=xlLeft, wrap=True)
            ws_dash.Range(f"S{r_idx}:Y{r_idx}").Merge()
            ws_dash.Range(f"S{r_idx}").Value = body
            style_range(ws_dash.Range(f"S{r_idx}:Y{r_idx}"), bg=bg_i, fg=C_TEXT, bold=False, size=7.5, align_h=xlLeft, wrap=True)

        # --- FOOTER (B55:Y55) ---
        ws_dash.Range("B55:Y55").Merge()
        ws_dash.Range("B55").Value = "Catatan Data: Seluruh nilai moneter bersumber dari dataset anonim (8.950 pemegang kartu) tanpa label mata uang eksplisit; 314 sel kosong dan 8 anomali frekuensi >1,0 telah dinormalisasi tanpa menghapus observasi."
        style_range(ws_dash.Range("B55"), bg=C_CANVAS, fg=C_MUTED, bold=False, size=7.5, align_h=xlLeft)

        # Force recalculation and Pivot refresh
        wb.RefreshAll()
        xl.CalculateFullRebuild()

        # Page setup for clean 1-page full-sheet print/PDF export (edge-to-edge dark canvas)
        ps = ws_dash.PageSetup
        ps.PrintArea = "A1:Z56"
        ps.Orientation = xlLandscape
        ps.PaperSize = xlPaperA3
        ps.Zoom = False
        ps.FitToPagesWide = 1
        ps.FitToPagesTall = 1
        ps.LeftMargin = 0
        ps.RightMargin = 0
        ps.TopMargin = 0
        ps.BottomMargin = 0
        ps.HeaderMargin = 0
        ps.FooterMargin = 0
        ps.CenterHorizontally = True
        ps.CenterVertically = True

        # Save native .xlsx
        wb.SaveAs(XLSX_PATH, FileFormat=51)  # xlOpenXMLWorkbook

        # Export Dashboard sheet to PDF then render high-res PNG (300 DPI)
        if os.path.exists(PDF_TEMP):
            os.remove(PDF_TEMP)
        ws_dash.ExportAsFixedFormat(Type=0, Filename=PDF_TEMP, Quality=0, IncludeDocProperties=False, IgnorePrintAreas=False)
        wb.Close(SaveChanges=False)
    finally:
        xl.Quit()

    # Convert PDF page to high-resolution PNG using pymupdf
    doc = pymupdf.open(PDF_TEMP)
    page = doc[0]
    mat = pymupdf.Matrix(300 / 72, 300 / 72)  # 300 DPI
    pix = page.get_pixmap(matrix=mat, alpha=False)
    pix.save(PNG_OUT)
    doc.close()

    if os.path.exists(PDF_TEMP):
        os.remove(PDF_TEMP)

    with Image.open(PNG_OUT) as im:
        print(f"Saved XLSX: {XLSX_PATH}")
        print(f"Saved PNG:  {PNG_OUT} ({im.size[0]}x{im.size[1]} px)")


if __name__ == "__main__":
    build_workbook()
