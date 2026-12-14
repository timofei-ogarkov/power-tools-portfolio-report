"""Where things live in portfolio_report.xlsm.

build_workbook.py writes the cells from these constants and check.py reads
them back, so the two can never drift apart. Rows are 1-based Excel rows.
"""

WORKBOOK = "portfolio_report.xlsm"

# sheet order follows the brief; Calc_SKU is a helper sheet at the end
README, PRODUCTS, SALES, COMP = "README", "Products", "Sales_Weekly", "Competitor_Prices"
DQ, PRICE, WEEKLY, MONTHLY, CALC = "DQ_Checks", "Price_Index", "Weekly_Report", "Monthly_Report", "Calc_SKU"
SHEETS = [README, PRODUCTS, SALES, COMP, DQ, PRICE, WEEKLY, MONTHLY, CALC]
RAW_SHEETS = {PRODUCTS, SALES, COMP}

TBL_PRODUCTS, TBL_SALES, TBL_COMP = "tblProducts", "tblSales", "tblComp"

COUNTRIES = ["HU", "RO", "RS", "BG"]
COMPETITORS = ["Competitor A", "Competitor B", "Competitor C"]
CATEGORIES = ["Drills", "Drill Drivers", "Angle Grinders", "Rotary Hammers", "Jigsaws",
              "Batteries & Chargers"]
NO_CATEGORY = "(no category)"

# input cells (the only typed numbers outside the raw sheets)
INPUT_NAMES = {
    "OutlierFactor": (DQ, "C4", 3),
    "PriceThreshold": (PRICE, "C4", 0.10),
    "ReportDate": (WEEKLY, "C2", None),        # written by the macro
}
OTHER_NAMES = {
    "LatestWeek": (WEEKLY, "F3"),
    "MacroStatus": (README, "B4"),
}

# ---- DQ_Checks ----
DQ_CHECKS = ["Empty EAN", "Duplicate SKU", "Price outlier", "Missing category"]
DQ_SUMMARY_HEADER = 6
DQ_SUMMARY_FIRST = 7             # rows 7..10, total in 11
DQ_COUNT_COL, DQ_LIST_COL = "C", "E"
DQ_DETAIL_HEADER = 14
DQ_DETAIL_FIRST = 15             # one row per product record

# ---- Calc_SKU ----
CALC_HEADER = 4
CALC_FIRST = 5                   # one row per unique SKU

# ---- Price_Index ----
PI_SUMMARY_HEADER = 6
PI_SUMMARY_FIRST = 7             # 6 categories + (no category), then "All categories"
PI_SKU_HEADER = 22
PI_SKU_FIRST = 23

# ---- Weekly_Report ----
WK_KPI_LABEL_ROW, WK_KPI_ROW = 4, 5
WK_HEADER = 8
WK_FIRST = 9                     # 26 weeks
WK_N = 26
WK_TOTAL_COL = "G"
WK_COUNTRY_HEADER = 39           # countries 40..43, total 44
WK_CAT_HEADER = 48               # 7 rows from 49, total after
WK_TOP_HEADER = 60               # top-10 from 61
WK_PIVOT_ANCHOR = "V8"

# ---- Monthly_Report ----
MO_HEADER = 5
MO_FIRST = 6                     # 6 months
MO_N = 6
MO_MARGIN_HEADER = 16            # categories 17..23, total 24
MO_GM_HEADER = 28                # category x month GM% 29..35, total 36
MO_PIVOT_ANCHOR = "V5"
