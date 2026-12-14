"""Build portfolio_report.xlsm from the CSV files in ./data.

    python build_workbook.py            # write the workbook (formulas, charts, macro)
    python build_workbook.py --excel    # ...then open it in Excel for Mac, run the
                                        # macro once (builds + refreshes the PivotTables,
                                        # stamps the date, exports the PDF) and save,
                                        # so the file carries Excel-calculated values

Every number outside the three raw-data sheets is a formula. The only typed
numbers are the three named inputs listed in layout.INPUT_NAMES.
"""
from __future__ import annotations

import argparse
import io
import csv
import subprocess
import sys
from datetime import date
from pathlib import Path

import xlsxwriter
from xlsxwriter.utility import xl_rowcol_to_cell

import layout as L
sys.path.insert(0, str(Path(__file__).parent / "tools"))
from vba_project import build_vba_project  # noqa: E402

ROOT = Path(__file__).parent
DATA = ROOT / "data"
VBA_DIR = ROOT / "vba"

NAVY, TEAL, AMBER, PURPLE, GREY = "#1F3A5F", "#2A9D8F", "#E0A040", "#7B6BB1", "#8A8F98"
COUNTRY_COLORS = {"HU": NAVY, "RO": TEAL, "RS": AMBER, "BG": PURPLE}
RED_FILL, GREEN_FILL, GREY_FILL = "#F8D7DA", "#D9F2E6", "#EDEDED"
FONT = "Arial"


# --------------------------------------------------------------------------
def read_csv(name: str) -> list[dict]:
    with open(DATA / name, encoding="utf-8") as f:
        return list(csv.DictReader(f))


def d(s: str) -> date:
    return date.fromisoformat(s)


class Fmt:
    """Format factory: every format is Arial 10 unless told otherwise."""

    def __init__(self, wb: xlsxwriter.Workbook):
        self.wb = wb
        self.cache: dict = {}

    def __call__(self, **kw):
        key = tuple(sorted(kw.items()))
        if key not in self.cache:
            props = {"font_name": FONT, "font_size": 10, "valign": "vcenter"}
            props.update(kw)
            self.cache[key] = self.wb.add_format(props)
        return self.cache[key]


def build(out: Path) -> Path:
    products = read_csv("products.csv")
    sales = read_csv("sales_weekly.csv")
    comp = read_csv("competitor_prices.csv")
    n_prod = len(products)
    n_sku = len({p["sku"] for p in products})

    wb = xlsxwriter.Workbook(str(out), {"use_future_functions": True})
    wb.formats[0].set_font_name(FONT)
    wb.formats[0].set_font_size(10)
    wb.set_properties({"title": "Brand H Power Tools Portfolio Report",
                       "subject": "Weekly / monthly sales, price index and data quality (fictional data)",
                       "author": "Product Portfolio Intern (portfolio project)"})
    F = Fmt(wb)

    title = F(bold=True, font_size=14, font_color=NAVY)
    subtitle = F(italic=True, font_color="#5A5F66", font_size=9)
    section = F(bold=True, font_size=11, font_color=NAVY)
    header = F(bold=True, font_color="white", bg_color=NAVY, border=1, border_color="#C9CED6",
               text_wrap=True, align="center")
    header_l = F(bold=True, font_color="white", bg_color=NAVY, border=1, border_color="#C9CED6",
                 text_wrap=True, align="left")
    txt = F()
    wrap = F(text_wrap=True, valign="top")
    eur0 = F(num_format="#,##0")
    eur2 = F(num_format="#,##0.00")
    int0 = F(num_format="#,##0")
    pct = F(num_format="0.0%")
    pct_s = F(num_format="+0.0%;-0.0%;0.0%")
    idx = F(num_format="0.00")
    dmy = F(num_format="dd.mm.yyyy", align="left")
    mon = F(num_format="mmm yyyy", align="left")
    link = F(font_color="#00703C")
    tot_txt = F(bold=True, top=1)
    tot_eur0 = F(bold=True, top=1, num_format="#,##0")
    tot_int0 = F(bold=True, top=1, num_format="#,##0")
    tot_pct = F(bold=True, top=1, num_format="0.0%")
    tot_pct_s = F(bold=True, top=1, num_format="+0.0%;-0.0%;0.0%")
    tot_idx = F(bold=True, top=1, num_format="0.00")
    inp_num = F(font_color="#0000FF", bg_color="#FFF2CC", border=1, num_format="0.0")
    inp_pct = F(font_color="#0000FF", bg_color="#FFF2CC", border=1, num_format="0%")
    inp_date = F(font_color="#0000FF", bg_color="#FFF2CC", border=1, num_format="dd.mm.yyyy", align="left")
    kpi_lbl = F(font_color="#5A5F66", font_size=9)
    kpi_eur = F(bold=True, font_size=14, font_color=NAVY, num_format="#,##0")
    kpi_pct = F(bold=True, font_size=14, font_color=NAVY, num_format="+0.0%;-0.0%;0.0%")
    kpi_pct_plain = F(bold=True, font_size=14, font_color=NAVY, num_format="0.0%")
    red_cf = wb.add_format({"bg_color": RED_FILL, "font_color": "#9C0006"})
    green_cf = wb.add_format({"bg_color": GREEN_FILL, "font_color": "#006100"})
    grey_cf = wb.add_format({"bg_color": GREY_FILL, "font_color": "#5A5F66", "italic": True})

    ws = {name: wb.add_worksheet(name) for name in L.SHEETS}
    wb.set_vba_name("ThisWorkbook")
    for i, name in enumerate(L.SHEETS, start=1):
        ws[name].set_vba_name(f"Sheet{i}")

    def dyn(sheet, cell, formula, fmt=None):
        """Single-cell dynamic-array formula (no implicit intersection)."""
        sheet.write_dynamic_array_formula(f"{cell}:{cell}", formula, fmt)

    def chart_style(ch, title_text, y_fmt=None, legend=False, x_fmt=None):
        ch.set_title({"name": title_text, "name_font": {"name": FONT, "size": 11, "bold": True,
                                                        "color": NAVY}, "overlay": False})
        ch.set_chartarea({"border": {"none": True}})
        ch.set_plotarea({"border": {"none": True}})
        axis_font = {"name": FONT, "size": 9, "color": "#5A5F66"}
        ch.set_x_axis({"num_font": axis_font, "line": {"color": "#C9CED6"},
                       **({"num_format": x_fmt} if x_fmt else {})})
        ch.set_y_axis({"num_font": axis_font, "line": {"none": True},
                       "major_gridlines": {"visible": True, "line": {"color": "#E6E8EC"}},
                       **({"num_format": y_fmt} if y_fmt else {})})
        if legend:
            ch.set_legend({"position": "bottom", "font": {"name": FONT, "size": 9}})
        else:
            ch.set_legend({"none": True})

    # ======================================================================
    # Raw sheets as Excel Tables
    # ======================================================================
    s = ws[L.PRODUCTS]
    s.add_table(0, 0, n_prod, 6, {
        "name": L.TBL_PRODUCTS, "style": "Table Style Light 9",
        "columns": [{"header": "sku"}, {"header": "ean"}, {"header": "name"}, {"header": "category"},
                    {"header": "launch_date", "format": dmy}, {"header": "list_price_eur", "format": eur2},
                    {"header": "unit_cost_eur", "format": eur2}],
        "data": [[p["sku"], p["ean"] or None, p["name"], p["category"] or None, d(p["launch_date"]),
                  float(p["list_price_eur"]), float(p["unit_cost_eur"])] for p in products]})
    s.set_column("A:B", 15)
    s.set_column("C:C", 44)
    s.set_column("D:D", 20)
    s.set_column("E:G", 14)
    s.freeze_panes(1, 0)

    s = ws[L.SALES]
    s.add_table(0, 0, len(sales), 4, {
        "name": L.TBL_SALES, "style": "Table Style Light 9",
        "columns": [{"header": "week", "format": dmy}, {"header": "country"}, {"header": "sku"},
                    {"header": "units", "format": int0}, {"header": "revenue_eur", "format": eur2}],
        "data": [[d(r["week"]), r["country"], r["sku"], int(r["units"]), float(r["revenue_eur"])]
                 for r in sales]})
    s.set_column("A:E", 14)
    s.freeze_panes(1, 0)

    s = ws[L.COMP]
    s.add_table(0, 0, len(comp), 3, {
        "name": L.TBL_COMP, "style": "Table Style Light 9",
        "columns": [{"header": "sku"}, {"header": "competitor"},
                    {"header": "competitor_price_eur", "format": eur2}, {"header": "checked_on", "format": dmy}],
        "data": [[r["sku"], r["competitor"], float(r["competitor_price_eur"]), d(r["checked_on"])] for r in comp]})
    s.set_column("A:D", 20)
    s.freeze_panes(1, 0)

    for name, (sheet, cell, _) in L.INPUT_NAMES.items():
        col = "".join(c for c in cell if c.isalpha())
        row = "".join(c for c in cell if c.isdigit())
        wb.define_name(name, f"={sheet}!${col}${row}")
    for name, (sheet, cell) in L.OTHER_NAMES.items():
        col = "".join(c for c in cell if c.isalpha())
        row = "".join(c for c in cell if c.isdigit())
        wb.define_name(name, f"={sheet}!${col}${row}")

    # ======================================================================
    # Calc_SKU: one row per unique SKU (helper for reports and price index)
    # ======================================================================
    s = ws[L.CALC]
    s.write("A1", "Calc_SKU: one row per unique SKU (helper sheet)", title)
    s.write("A2", "First record wins when a SKU is duplicated in Products (see DQ_Checks). "
                  "All columns are formulas.", subtitle)
    hdr = ["#", "SKU", "Name", "Category", "List price, EUR", "Unit cost, EUR", "Units", "Revenue, EUR",
           "COGS, EUR", "Gross margin, EUR", "GM %", "Latest week revenue, EUR", "Revenue rank"]
    s.write_row(L.CALC_HEADER - 1, 0, hdr, header)
    c_first, c_last = L.CALC_FIRST, L.CALC_FIRST + n_sku - 1
    for r in range(c_first, c_last + 1):
        s.write_formula(f"A{r}", f"=ROW()-ROW($A${L.CALC_HEADER})", int0)
        dyn(s, f"B{r}", f'=IFERROR(INDEX(UNIQUE({L.TBL_PRODUCTS}[sku]),A{r}),"")')
        s.write_formula(f"C{r}", f"=XLOOKUP(B{r},{L.TBL_PRODUCTS}[sku],{L.TBL_PRODUCTS}[name])")
        s.write_formula(f"D{r}", f'=IF(XLOOKUP(B{r},{L.TBL_PRODUCTS}[sku],{L.TBL_PRODUCTS}[category])&""="",'
                                 f'"{L.NO_CATEGORY}",XLOOKUP(B{r},{L.TBL_PRODUCTS}[sku],{L.TBL_PRODUCTS}[category]))')
        s.write_formula(f"E{r}", f"=XLOOKUP(B{r},{L.TBL_PRODUCTS}[sku],{L.TBL_PRODUCTS}[list_price_eur])", eur2)
        s.write_formula(f"F{r}", f"=XLOOKUP(B{r},{L.TBL_PRODUCTS}[sku],{L.TBL_PRODUCTS}[unit_cost_eur])", eur2)
        s.write_formula(f"G{r}", f"=SUMIFS({L.TBL_SALES}[units],{L.TBL_SALES}[sku],B{r})", int0)
        s.write_formula(f"H{r}", f"=SUMIFS({L.TBL_SALES}[revenue_eur],{L.TBL_SALES}[sku],B{r})", eur0)
        s.write_formula(f"I{r}", f"=G{r}*F{r}", eur0)
        s.write_formula(f"J{r}", f"=H{r}-I{r}", eur0)
        s.write_formula(f"K{r}", f'=IF(H{r}=0,"",J{r}/H{r})', pct)
        s.write_formula(f"L{r}", f"=SUMIFS({L.TBL_SALES}[revenue_eur],{L.TBL_SALES}[sku],B{r},"
                                 f"{L.TBL_SALES}[week],LatestWeek)", eur0)
        s.write_formula(f"M{r}", f"=RANK(H{r},$H${c_first}:$H${c_last})+COUNTIF($H${c_first}:H{r},H{r})-1", int0)
    s.set_column("A:A", 5)
    s.set_column("B:B", 12)
    s.set_column("C:C", 42)
    s.set_column("D:D", 20)
    s.set_column("E:M", 13)
    s.freeze_panes(L.CALC_HEADER, 2)

    def calc(col: str) -> str:
        return f"{L.CALC}!${col}${c_first}:${col}${c_last}"

    # ======================================================================
    # DQ_Checks
    # ======================================================================
    s = ws[L.DQ]
    s.write("A1", "Data quality checks: product master (Products)", title)
    s.write("A2", "One row per check. Counts and SKU lists are formulas over tblProducts; the row-level "
                  "block below shows which record fails which check.", subtitle)
    s.write("A4", "Price outlier factor (x category median)", txt)
    s.write_number("C4", L.INPUT_NAMES["OutlierFactor"][2], inp_num)
    s.write("D4", "<- input: a list price above this multiple of its category median is flagged", subtitle)
    s.write_row(L.DQ_SUMMARY_HEADER - 1, 0, ["Check", "Rule", "Violations", "Status", "Problem SKUs"], header_l)
    det_first, det_last = L.DQ_DETAIL_FIRST, L.DQ_DETAIL_FIRST + n_prod - 1
    det = lambda col: f"${col}${det_first}:${col}${det_last}"  # noqa: E731
    P = L.TBL_PRODUCTS
    rules = [
        ("Empty EAN", "ean is blank",
         f"=COUNTBLANK({P}[ean])",
         f'=TEXTJOIN(", ",TRUE,FILTER({P}[sku],{P}[ean]="","-"))'),
        ("Duplicate SKU", "extra records that repeat an existing SKU",
         f"=ROWS({P}[sku])-COUNTA(UNIQUE({P}[sku]))",
         f'=TEXTJOIN(", ",TRUE,UNIQUE(FILTER({P}[sku],COUNTIF({P}[sku],{P}[sku])>1,"-")))'),
        ("Price outlier", "list price > OutlierFactor x median list price of its category",
         f"=SUM({det('H')})",
         f'=TEXTJOIN(", ",TRUE,FILTER({det("B")},{det("H")}=1,"-"))'),
        ("Missing category", "category is blank",
         f"=COUNTBLANK({P}[category])",
         f'=TEXTJOIN(", ",TRUE,FILTER({P}[sku],{P}[category]="","-"))'),
    ]
    for i, (name, rule, count_f, list_f) in enumerate(rules):
        r = L.DQ_SUMMARY_FIRST + i
        s.write(f"A{r}", name, F(bold=True))
        s.write(f"B{r}", rule, txt)
        dyn(s, f"C{r}", count_f, int0)
        s.write_formula(f"D{r}", f'=IF(C{r}=0,"OK","Fix")', F(align="center"))
        dyn(s, f"E{r}", list_f, txt)
    tr = L.DQ_SUMMARY_FIRST + len(rules)
    s.write(f"A{tr}", "Total", tot_txt)
    s.write(f"B{tr}", "", tot_txt)
    s.write_formula(f"C{tr}", f"=SUM(C{L.DQ_SUMMARY_FIRST}:C{tr - 1})", tot_int0)
    s.write(f"D{tr}", "", tot_txt)
    s.write(f"E{tr}", "", tot_txt)
    s.conditional_format(f"D{L.DQ_SUMMARY_FIRST}:D{tr - 1}", {"type": "cell", "criteria": "==",
                                                              "value": '"Fix"', "format": red_cf})
    s.conditional_format(f"D{L.DQ_SUMMARY_FIRST}:D{tr - 1}", {"type": "cell", "criteria": "==",
                                                              "value": '"OK"', "format": green_cf})

    s.write(f"A{L.DQ_DETAIL_HEADER - 1}", "Row-level checks: one row per record in Products (1 = fails the check)",
            section)
    s.write_row(L.DQ_DETAIL_HEADER - 1, 0, ["Row", "SKU", "Category", "List price, EUR", "Category median, EUR",
                                            "Empty EAN", "Duplicate SKU", "Price outlier", "Missing category",
                                            "Issues"], header)
    for r in range(det_first, det_last + 1):
        s.write_formula(f"A{r}", f"=ROW()-ROW($A${L.DQ_DETAIL_HEADER})", int0)
        s.write_formula(f"B{r}", f"=INDEX({P}[sku],$A{r})")
        s.write_formula(f"C{r}", f'=INDEX({P}[category],$A{r})&""')
        s.write_formula(f"D{r}", f"=INDEX({P}[list_price_eur],$A{r})", eur2)
        dyn(s, f"E{r}", f'=IF(C{r}="","",MEDIAN(IF({P}[category]=C{r},{P}[list_price_eur])))', eur2)
        s.write_formula(f"F{r}", f'=--(INDEX({P}[ean],$A{r})&""="")', F(align="center"))
        s.write_formula(f"G{r}", f"=--(COUNTIF(INDEX({P}[sku],1):INDEX({P}[sku],$A{r}),B{r})>1)",
                        F(align="center"))
        s.write_formula(f"H{r}", f"=IF(C{r}=\"\",0,--(D{r}>OutlierFactor*E{r}))", F(align="center"))
        s.write_formula(f"I{r}", f'=--(C{r}="")', F(align="center"))
        s.write_formula(f"J{r}", f"=SUM(F{r}:I{r})", F(align="center", bold=True))
    s.conditional_format(f"F{det_first}:I{det_last}", {"type": "cell", "criteria": "==", "value": 1,
                                                       "format": red_cf})
    s.conditional_format(f"A{det_first}:D{det_last}", {"type": "formula", "criteria": f"=$J{det_first}>0",
                                                       "format": F(bold=True)})
    s.set_column("A:A", 22)
    s.set_column("B:B", 44)
    s.set_column("C:C", 18)
    s.set_column("D:D", 14)
    s.set_column("E:E", 60)
    s.set_column("F:J", 11)
    s.freeze_panes(L.DQ_DETAIL_HEADER, 0)

    # ======================================================================
    # Price_Index
    # ======================================================================
    s = ws[L.PRICE]
    C = L.TBL_COMP
    s.write("A1", "Price index vs competitors", title)
    s.write("A2", "Price index = our list price / average price of comparable competitor products. "
                  "1.00 = at market; 1.10 = 10% above market.", subtitle)
    s.write("A4", "Above / below market threshold", txt)
    s.write_number("C4", L.INPUT_NAMES["PriceThreshold"][2], inp_pct)
    s.write("D4", "<- input: SKUs with index above 1 + threshold are highlighted red", subtitle)

    sku_first, sku_last = L.PI_SKU_FIRST, L.PI_SKU_FIRST + n_sku - 1
    rng = lambda col: f"${col}${sku_first}:${col}${sku_last}"  # noqa: E731
    s.write_row(L.PI_SUMMARY_HEADER - 1, 0, ["Category", "SKUs in index", "Avg price index", "vs market",
                                             "SKUs above market", "SKUs below market", "Excluded SKUs"], header)
    cat_rows = L.CATEGORIES + [L.NO_CATEGORY]
    for i, cat in enumerate(cat_rows):
        r = L.PI_SUMMARY_FIRST + i
        s.write(f"A{r}", cat, F(bold=True))
        s.write_formula(f"B{r}", f"=COUNTIFS({rng('D')},$A{r},{rng('P')},1)", int0)
        s.write_formula(f"C{r}", f'=IFERROR(AVERAGEIFS({rng("L")},{rng("D")},$A{r},{rng("P")},1),"")', idx)
        s.write_formula(f"D{r}", f'=IF(C{r}="","",C{r}-1)', pct_s)
        s.write_formula(f"E{r}", f'=COUNTIFS({rng("D")},$A{r},{rng("N")},"Above market")', int0)
        s.write_formula(f"F{r}", f'=COUNTIFS({rng("D")},$A{r},{rng("N")},"Below market")', int0)
        s.write_formula(f"G{r}", f"=COUNTIFS({rng('D')},$A{r},{rng('P')},0)", int0)
    ar = L.PI_SUMMARY_FIRST + len(cat_rows)
    s.write(f"A{ar}", "All categories", tot_txt)
    s.write_formula(f"B{ar}", f"=SUM(B{L.PI_SUMMARY_FIRST}:B{ar - 1})", tot_int0)
    s.write_formula(f"C{ar}", f'=IFERROR(AVERAGEIFS({rng("L")},{rng("P")},1),"")', tot_idx)
    s.write_formula(f"D{ar}", f'=IF(C{ar}="","",C{ar}-1)', tot_pct_s)
    for col in "EFG":
        s.write_formula(f"{col}{ar}", f"=SUM({col}{L.PI_SUMMARY_FIRST}:{col}{ar - 1})", tot_int0)
    s.conditional_format(f"D{L.PI_SUMMARY_FIRST}:D{ar}", {"type": "formula",
                         "criteria": f"=AND(ISNUMBER(D{L.PI_SUMMARY_FIRST}),D{L.PI_SUMMARY_FIRST}>PriceThreshold)",
                         "format": red_cf})
    s.write(f"A{ar + 2}", "Excluded = no competitor price found, or the list price is flagged as a data error "
                          "on DQ_Checks (it would distort the average).", subtitle)

    ch = wb.add_chart({"type": "bar"})
    ch.add_series({"name": "Our price vs market",
                   "categories": [L.PRICE, L.PI_SUMMARY_FIRST - 1, 0, L.PI_SUMMARY_FIRST + len(L.CATEGORIES) - 2, 0],
                   "values": [L.PRICE, L.PI_SUMMARY_FIRST - 1, 3, L.PI_SUMMARY_FIRST + len(L.CATEGORIES) - 2, 3],
                   "fill": {"color": NAVY}, "invert_if_negative": True, "invert_if_negative_color": TEAL,
                   "data_labels": {"value": True, "num_format": "+0%;-0%", "font": {"name": FONT, "size": 9}},
                   "gap": 60})
    chart_style(ch, "Price position by category (avg index - 1)", y_fmt="+0%;-0%")
    ch.set_y_axis({"reverse": True, "label_position": "low", "num_font": {"name": FONT, "size": 9},
                   "line": {"color": "#C9CED6"}})
    ch.set_x_axis({"num_format": "+0%;-0%", "num_font": {"name": FONT, "size": 9, "color": "#5A5F66"},
                   "major_gridlines": {"visible": True, "line": {"color": "#E6E8EC"}}, "line": {"none": True}})
    ch.set_size({"width": 560, "height": 300})
    s.insert_chart("I4", ch)

    s.write(f"A{L.PI_SKU_HEADER - 1}", "Price index by SKU", section)
    s.write_row(L.PI_SKU_HEADER - 1, 0, ["#", "SKU", "Name", "Category", "Our list price, EUR", *L.COMPETITORS,
                                         "Avg competitor, EUR", "Min competitor, EUR", "Competitors found",
                                         "Price index", "vs market", "Position", "Data error (DQ)",
                                         "In category avg"], header)
    for k, r in enumerate(range(sku_first, sku_last + 1)):
        cr = c_first + k
        s.write_formula(f"A{r}", f"=ROW()-ROW($A${L.PI_SKU_HEADER})", int0)
        s.write_formula(f"B{r}", f"={L.CALC}!B{cr}", link)
        s.write_formula(f"C{r}", f"={L.CALC}!C{cr}", link)
        s.write_formula(f"D{r}", f"={L.CALC}!D{cr}", link)
        s.write_formula(f"E{r}", f"={L.CALC}!E{cr}", F(font_color="#00703C", num_format="#,##0.00"))
        for j, col in enumerate("FGH"):
            s.write_formula(f"{col}{r}", f'=IFERROR(AVERAGEIFS({C}[competitor_price_eur],{C}[sku],$B{r},'
                                         f'{C}[competitor],{col}${L.PI_SKU_HEADER}),"")', eur2)
        s.write_formula(f"I{r}", f'=IFERROR(AVERAGEIFS({C}[competitor_price_eur],{C}[sku],$B{r}),"")', eur2)
        s.write_formula(f"J{r}", f'=IF(K{r}=0,"",MINIFS({C}[competitor_price_eur],{C}[sku],$B{r}))', eur2)
        s.write_formula(f"K{r}", f"=COUNTIFS({C}[sku],$B{r})", F(align="center"))
        s.write_formula(f"L{r}", f'=IF(K{r}=0,"",E{r}/I{r})', idx)
        s.write_formula(f"M{r}", f'=IF(L{r}="","",L{r}-1)', pct_s)
        s.write_formula(f"N{r}", f'=IF(O{r}=1,"Data error",IF(L{r}="","No comparison",'
                                 f'IF(L{r}>1+PriceThreshold,"Above market",'
                                 f'IF(L{r}<1-PriceThreshold,"Below market","In line"))))')
        s.write_formula(f"O{r}", f"=--(COUNTIFS({L.DQ}!$B${det_first}:$B${det_last},$B{r},"
                                 f"{L.DQ}!$H${det_first}:$H${det_last},1)>0)", F(align="center"))
        s.write_formula(f"P{r}", f'=IF(AND(L{r}<>"",O{r}=0),1,0)', F(align="center"))
    s.conditional_format(f"A{sku_first}:P{sku_last}", {"type": "formula",
                         "criteria": f'=$N{sku_first}="Data error"', "format": grey_cf})
    s.conditional_format(f"A{sku_first}:P{sku_last}", {"type": "formula",
                         "criteria": f'=$N{sku_first}="Above market"', "format": red_cf})
    s.conditional_format(f"A{sku_first}:P{sku_last}", {"type": "formula",
                         "criteria": f'=$N{sku_first}="Below market"', "format": green_cf})
    s.set_column("A:A", 22)
    s.set_column("B:B", 13)
    s.set_column("C:C", 40)
    s.set_column("D:D", 20)
    s.set_column("E:P", 12)
    s.freeze_panes(L.PI_SKU_HEADER, 3)

    # ======================================================================
    # Weekly_Report
    # ======================================================================
    s = ws[L.WEEKLY]
    S = L.TBL_SALES
    s.write("A1", "Brand H Power Tools: weekly sales report, South-East Europe (HU, RO, RS, BG)", title)
    s.write("A2", "Report date", F(bold=True))
    s.write_datetime("C2", date(2026, 12, 14), inp_date)
    s.write("D2", "Data from", kpi_lbl)
    s.write_formula("E2", f"=MIN({S}[week])", dmy)
    s.write("F2", "to", kpi_lbl)
    s.write_formula("G2", f"=MAX({S}[week])+6", dmy)
    s.write("D3", "Latest week starting", kpi_lbl)
    s.write_formula("F3", f"=MAX({S}[week])", dmy)
    s.write("H2", "<- set by the macro", subtitle)

    wf, wl = L.WK_FIRST, L.WK_FIRST + L.WK_N - 1
    kpis = [
        ("A", "Revenue in period, EUR", f"=SUM({S}[revenue_eur])", kpi_eur),
        ("C", "Units in period", f"=SUM({S}[units])", kpi_eur),
        ("E", "Latest week revenue, EUR", f"=SUMIFS({S}[revenue_eur],{S}[week],LatestWeek)", kpi_eur),
        ("G", "Latest week vs previous", f"=E5/SUMIFS({S}[revenue_eur],{S}[week],LatestWeek-7)-1", kpi_pct),
        ("I", "Gross margin", f"=(A5-SUM({calc('I')}))/A5", kpi_pct_plain),
    ]
    for col, label, formula, fmt in kpis:
        nxt = chr(ord(col) + 1)                      # each KPI spans two columns
        s.merge_range(f"{col}{L.WK_KPI_LABEL_ROW}:{nxt}{L.WK_KPI_LABEL_ROW}", label, kpi_lbl)
        s.merge_range(f"{col}{L.WK_KPI_ROW}:{nxt}{L.WK_KPI_ROW}", "", fmt)
        s.write_formula(f"{col}{L.WK_KPI_ROW}", formula, fmt)

    s.write(f"A{L.WK_HEADER - 1}", "Revenue by week and country, EUR", section)
    s.write_row(L.WK_HEADER - 1, 0, ["Wk", "Week starting", *L.COUNTRIES, "Total", "vs prev. week", "Units"],
                header)
    for r in range(wf, wl + 1):
        s.write_formula(f"A{r}", f"=ROW()-ROW($A${L.WK_HEADER})", int0)
        s.write_formula(f"B{r}", f"=MIN({S}[week])+7*(A{r}-1)", dmy)
        for j, cc in enumerate(L.COUNTRIES):
            col = "CDEF"[j]
            s.write_formula(f"{col}{r}", f"=SUMIFS({S}[revenue_eur],{S}[week],$B{r},{S}[country],{col}${L.WK_HEADER})",
                            eur0)
        s.write_formula(f"G{r}", f"=SUM(C{r}:F{r})", F(bold=True, num_format="#,##0"))
        s.write_formula(f"H{r}", f'=IF(A{r}=1,"",G{r}/G{r - 1}-1)', pct_s)
        s.write_formula(f"I{r}", f"=SUMIFS({S}[units],{S}[week],$B{r})", int0)
    t = wl + 1
    s.write(f"A{t}", "Total", tot_txt)
    s.write(f"B{t}", "", tot_txt)
    for col in "CDEFG":
        s.write_formula(f"{col}{t}", f"=SUM({col}{wf}:{col}{wl})", tot_eur0)
    s.write(f"H{t}", "", tot_txt)
    s.write_formula(f"I{t}", f"=SUM(I{wf}:I{wl})", tot_int0)
    s.conditional_format(f"H{wf}:H{wl}", {"type": "cell", "criteria": "<", "value": -0.05, "format": red_cf})
    s.conditional_format(f"H{wf}:H{wl}", {"type": "cell", "criteria": ">", "value": 0.05, "format": green_cf})

    # countries
    ch_ = L.WK_COUNTRY_HEADER
    s.write(f"A{ch_ - 1}", "Countries", section)
    s.write_row(ch_ - 1, 0, ["Country", "Revenue, EUR", "Share", "Units", "Avg net price, EUR",
                             "Latest week, EUR", "vs prev. week"], header)
    cf_, cl_ = ch_ + 1, ch_ + len(L.COUNTRIES)
    for i, cc in enumerate(L.COUNTRIES):
        r = cf_ + i
        s.write(f"A{r}", cc, F(bold=True))
        s.write_formula(f"B{r}", f"=SUMIFS({S}[revenue_eur],{S}[country],$A{r})", eur0)
        s.write_formula(f"C{r}", f"=B{r}/$B${cl_ + 1}", pct)
        s.write_formula(f"D{r}", f"=SUMIFS({S}[units],{S}[country],$A{r})", int0)
        s.write_formula(f"E{r}", f"=B{r}/D{r}", eur2)
        s.write_formula(f"F{r}", f"=SUMIFS({S}[revenue_eur],{S}[country],$A{r},{S}[week],LatestWeek)", eur0)
        s.write_formula(f"G{r}", f"=F{r}/SUMIFS({S}[revenue_eur],{S}[country],$A{r},{S}[week],LatestWeek-7)-1",
                        pct_s)
    t = cl_ + 1
    s.write(f"A{t}", "Total", tot_txt)
    s.write_formula(f"B{t}", f"=SUM(B{cf_}:B{cl_})", tot_eur0)
    s.write_formula(f"C{t}", f"=SUM(C{cf_}:C{cl_})", tot_pct)
    s.write_formula(f"D{t}", f"=SUM(D{cf_}:D{cl_})", tot_int0)
    s.write_formula(f"E{t}", f"=B{t}/D{t}", F(bold=True, top=1, num_format="#,##0.00"))
    s.write_formula(f"F{t}", f"=SUM(F{cf_}:F{cl_})", tot_eur0)
    s.write_formula(f"G{t}", f"=F{t}/SUMIFS({S}[revenue_eur],{S}[week],LatestWeek-7)-1", tot_pct_s)

    # categories
    kh = L.WK_CAT_HEADER
    s.write(f"A{kh - 1}", "Categories (period)", section)
    s.write_row(kh - 1, 0, ["Category", "Revenue, EUR", "Share", "Units", "Gross margin %"], header)
    kf, kl = kh + 1, kh + len(cat_rows)
    for i, cat in enumerate(cat_rows):
        r = kf + i
        s.write(f"A{r}", cat, F(bold=True))
        s.write_formula(f"B{r}", f"=SUMIFS({calc('H')},{calc('D')},$A{r})", eur0)
        s.write_formula(f"C{r}", f"=B{r}/$B${kl + 1}", pct)
        s.write_formula(f"D{r}", f"=SUMIFS({calc('G')},{calc('D')},$A{r})", int0)
        s.write_formula(f"E{r}", f'=IF(B{r}=0,"",SUMIFS({calc("J")},{calc("D")},$A{r})/B{r})', pct)
    t = kl + 1
    s.write(f"A{t}", "Total", tot_txt)
    for col, fm in (("B", tot_eur0), ("C", tot_pct), ("D", tot_int0)):
        s.write_formula(f"{col}{t}", f"=SUM({col}{kf}:{col}{kl})", fm)
    s.write_formula(f"E{t}", f"=SUM({calc('J')})/B{t}", tot_pct)

    # top 10
    th = L.WK_TOP_HEADER
    s.write(f"A{th - 1}", "Top-10 SKUs by revenue (period)", section)
    s.write_row(th - 1, 0, ["Rank", "SKU", "Name", "", "", "Category", "Revenue, EUR", "Units", "Share"], header)
    for k in range(10):
        r = th + 1 + k
        s.write_formula(f"A{r}", f"=ROW()-ROW($A${th})", int0)
        s.write_formula(f"B{r}", f"=XLOOKUP($A{r},{calc('M')},{calc('B')})")
        s.write_formula(f"C{r}", f"=XLOOKUP($A{r},{calc('M')},{calc('C')})")
        s.write_formula(f"F{r}", f"=XLOOKUP($A{r},{calc('M')},{calc('D')})")
        s.write_formula(f"G{r}", f"=XLOOKUP($A{r},{calc('M')},{calc('H')})", eur0)
        s.write_formula(f"H{r}", f"=XLOOKUP($A{r},{calc('M')},{calc('G')})", int0)
        s.write_formula(f"I{r}", f"=G{r}/$A${L.WK_KPI_ROW}", pct)
    s.set_column("A:A", 19)
    s.set_column("B:B", 13)
    s.set_column("C:E", 12)
    s.set_column("F:F", 18)
    s.set_column("G:G", 12)
    s.set_column("H:I", 11)
    s.set_column("J:J", 2)
    s.set_column("K:T", 9)
    s.set_column("U:U", 3)
    s.set_column("V:V", 14)
    s.set_column("W:AB", 11)
    s.write("V7", "PivotTable: revenue by week x country (built and refreshed by the macro)", section)

    # charts
    ch = wb.add_chart({"type": "line"})
    ch.add_series({"name": "Total revenue", "categories": [L.WEEKLY, wf - 1, 1, wl - 1, 1],
                   "values": [L.WEEKLY, wf - 1, 6, wl - 1, 6], "line": {"color": NAVY, "width": 2.25},
                   "marker": {"type": "circle", "size": 4, "fill": {"color": NAVY}, "border": {"color": NAVY}}})
    chart_style(ch, "Weekly revenue, EUR", y_fmt="#,##0", x_fmt="dd.mm")
    ch.set_x_axis({"num_format": "dd.mm", "num_font": {"name": FONT, "size": 8, "rotation": -45},
                   "line": {"color": "#C9CED6"}})
    ch.set_size({"width": 640, "height": 290})
    s.insert_chart(f"K{L.WK_HEADER - 1}", ch)

    ch = wb.add_chart({"type": "column", "subtype": "stacked"})
    for j, cc in enumerate(L.COUNTRIES):
        ch.add_series({"name": [L.WEEKLY, L.WK_HEADER - 1, 2 + j], "categories": [L.WEEKLY, wf - 1, 1, wl - 1, 1],
                       "values": [L.WEEKLY, wf - 1, 2 + j, wl - 1, 2 + j], "fill": {"color": COUNTRY_COLORS[cc]},
                       "gap": 40})
    chart_style(ch, "Weekly revenue by country, EUR", y_fmt="#,##0", legend=True)
    ch.set_x_axis({"num_format": "dd.mm", "num_font": {"name": FONT, "size": 8, "rotation": -45},
                   "line": {"color": "#C9CED6"}, "text_axis": True})   # a date axis would draw 1-day-wide bars
    ch.set_size({"width": 640, "height": 300})
    s.insert_chart(f"K{L.WK_HEADER + 14}", ch)

    ch = wb.add_chart({"type": "bar"})
    ch.add_series({"name": "Share of revenue", "categories": [L.WEEKLY, kf - 1, 0, kl - 1, 0],
                   "values": [L.WEEKLY, kf - 1, 2, kl - 1, 2], "fill": {"color": TEAL}, "gap": 50,
                   "data_labels": {"value": True, "num_format": "0%", "font": {"name": FONT, "size": 9}}})
    chart_style(ch, "Category share of revenue")
    ch.set_y_axis({"reverse": True, "num_font": {"name": FONT, "size": 9}, "line": {"color": "#C9CED6"}})
    ch.set_x_axis({"num_format": "0%", "num_font": {"name": FONT, "size": 9, "color": "#5A5F66"},
                   "major_gridlines": {"visible": True, "line": {"color": "#E6E8EC"}}, "line": {"none": True}})
    ch.set_size({"width": 640, "height": 250})
    s.insert_chart(f"K{ch_ - 1}", ch)

    ch = wb.add_chart({"type": "bar"})
    ch.add_series({"name": "Revenue", "categories": [L.WEEKLY, th, 1, th + 9, 1],
                   "values": [L.WEEKLY, th, 6, th + 9, 6], "fill": {"color": NAVY}, "gap": 50,
                   "data_labels": {"value": True, "num_format": "#,##0", "font": {"name": FONT, "size": 8}}})
    chart_style(ch, "Top-10 SKUs by revenue, EUR")
    ch.set_y_axis({"reverse": True, "num_font": {"name": FONT, "size": 9}, "line": {"color": "#C9CED6"}})
    ch.set_x_axis({"num_format": "#,##0", "num_font": {"name": FONT, "size": 9, "color": "#5A5F66"},
                   "major_gridlines": {"visible": True, "line": {"color": "#E6E8EC"}}, "line": {"none": True}})
    ch.set_size({"width": 640, "height": 300})
    s.insert_chart(f"K{ch_ + 13}", ch)

    s.set_landscape()
    s.set_paper(9)
    s.fit_to_pages(1, 0)
    s.set_margins(left=0.4, right=0.4, top=0.5, bottom=0.5)
    s.print_area(f"A1:T{th + 11}")
    s.set_h_pagebreaks([ch_ - 2])
    s.set_footer("&L&8Brand H (fictional data)&R&8Page &P of &N")
    s.hide_gridlines(2)
    s.activate()

    # ======================================================================
    # Monthly_Report
    # ======================================================================
    s = ws[L.MONTHLY]
    s.write("A1", "Brand H Power Tools: monthly sales and margin report", title)
    s.write("A2", "A week is counted in the month in which it starts (Monday). "
                  "Months with 5 weeks are compared on average weekly revenue.", subtitle)
    mh, mf, ml = L.MO_HEADER, L.MO_FIRST, L.MO_FIRST + L.MO_N - 1
    s.write(f"A{mh - 1}", "Revenue by month and country, EUR", section)
    s.write_row(mh - 1, 0, ["Month", *L.COUNTRIES, "Total", "vs prev. month", "Weeks",
                            "Avg weekly revenue", "Units"], header)
    wk_dates = f"{L.WEEKLY}!$B${wf}:$B${wl}"
    for r in range(mf, ml + 1):
        if r == mf:
            s.write_formula(f"A{r}", f"=EOMONTH(MIN({S}[week]),-1)+1", mon)
        else:
            s.write_formula(f"A{r}", f"=EDATE(A{r - 1},1)", mon)
        crit = f'{S}[week],">="&$A{r},{S}[week],"<"&EDATE($A{r},1)'
        for j in range(4):
            col = "BCDE"[j]
            s.write_formula(f"{col}{r}", f"=SUMIFS({S}[revenue_eur],{crit},{S}[country],{col}${mh})", eur0)
        s.write_formula(f"F{r}", f"=SUM(B{r}:E{r})", F(bold=True, num_format="#,##0"))
        s.write_formula(f"G{r}", f"=F{r}/F{r - 1}-1" if r > mf else '=""', pct_s)
        s.write_formula(f"H{r}", f'=COUNTIFS({wk_dates},">="&A{r},{wk_dates},"<"&EDATE(A{r},1))', int0)
        s.write_formula(f"I{r}", f"=F{r}/H{r}", eur0)
        s.write_formula(f"J{r}", f"=SUMIFS({S}[units],{crit})", int0)
    t = ml + 1
    s.write(f"A{t}", "Total", tot_txt)
    for col in "BCDEF":
        s.write_formula(f"{col}{t}", f"=SUM({col}{mf}:{col}{ml})", tot_eur0)
    s.write(f"G{t}", "", tot_txt)
    s.write_formula(f"H{t}", f"=SUM(H{mf}:H{ml})", tot_int0)
    s.write_formula(f"I{t}", f"=F{t}/H{t}", tot_eur0)
    s.write_formula(f"J{t}", f"=SUM(J{mf}:J{ml})", tot_int0)

    gh = L.MO_MARGIN_HEADER
    s.write(f"A{gh - 1}", "Gross margin by category (period)", section)
    s.write_row(gh - 1, 0, ["Category", "Revenue, EUR", "COGS, EUR", "Gross margin, EUR", "GM %",
                            "Share of margin"], header)
    gf, gl = gh + 1, gh + len(cat_rows)
    for i, cat in enumerate(cat_rows):
        r = gf + i
        s.write(f"A{r}", cat, F(bold=True))
        s.write_formula(f"B{r}", f"=SUMIFS({calc('H')},{calc('D')},$A{r})", eur0)
        s.write_formula(f"C{r}", f"=SUMIFS({calc('I')},{calc('D')},$A{r})", eur0)
        s.write_formula(f"D{r}", f"=B{r}-C{r}", eur0)
        s.write_formula(f"E{r}", f'=IF(B{r}=0,"",D{r}/B{r})', pct)
        s.write_formula(f"F{r}", f"=D{r}/$D${gl + 1}", pct)
    t = gl + 1
    s.write(f"A{t}", "Total", tot_txt)
    for col in "BCD":
        s.write_formula(f"{col}{t}", f"=SUM({col}{gf}:{col}{gl})", tot_eur0)
    s.write_formula(f"E{t}", f"=D{t}/B{t}", tot_pct)
    s.write_formula(f"F{t}", f"=SUM(F{gf}:F{gl})", tot_pct)

    mh2 = L.MO_GM_HEADER
    s.write(f"A{mh2 - 1}", "Gross margin % by category and month", section)
    s.write(f"A{mh2}", "Category", header_l)
    for j in range(L.MO_N):
        col = "BCDEFG"[j]
        s.write_formula(f"{col}{mh2}", f"=A{mf + j}", F(bold=True, font_color="white", bg_color=NAVY,
                                                         num_format="mmm yyyy", align="center", border=1,
                                                         border_color="#C9CED6"))
    s.write(f"H{mh2}", "Period", header)
    for i, cat in enumerate(cat_rows + ["All categories"]):
        r = mh2 + 1 + i
        is_total = cat == "All categories"
        s.write(f"A{r}", cat, tot_txt if is_total else F(bold=True))
        for j in range(L.MO_N):
            col = "BCDEFG"[j]
            crit = f'{S}[week],">="&{col}${mh2},{S}[week],"<"&EDATE({col}${mh2},1)'
            if is_total:
                rev = f"SUMIFS({S}[revenue_eur],{crit})"
                cogs = f"SUMPRODUCT({calc('F')}*SUMIFS({S}[units],{S}[sku],{calc('B')},{crit}))"
            else:
                rev = f"SUMPRODUCT(({calc('D')}=$A{r})*SUMIFS({S}[revenue_eur],{S}[sku],{calc('B')},{crit}))"
                cogs = (f"SUMPRODUCT(({calc('D')}=$A{r})*{calc('F')}"
                        f"*SUMIFS({S}[units],{S}[sku],{calc('B')},{crit}))")
            dyn(s, f"{col}{r}", f'=IFERROR(1-{cogs}/{rev},"")', tot_pct if is_total else pct)
        s.write_formula(f"H{r}", f"=E{gl + 1}" if is_total else f"=E{gf + i}", tot_pct if is_total else
                        F(bold=True, num_format="0.0%"))
    s.conditional_format(f"B{mh2 + 1}:G{mh2 + len(cat_rows)}", {"type": "3_color_scale",
                         "min_color": "#F8D7DA", "mid_color": "#FFFFFF", "max_color": "#D9F2E6"})

    ch = wb.add_chart({"type": "column", "subtype": "stacked"})
    for j, cc in enumerate(L.COUNTRIES):
        ch.add_series({"name": [L.MONTHLY, mh - 1, 1 + j], "categories": [L.MONTHLY, mf - 1, 0, ml - 1, 0],
                       "values": [L.MONTHLY, mf - 1, 1 + j, ml - 1, 1 + j], "fill": {"color": COUNTRY_COLORS[cc]},
                       "gap": 60})
    chart_style(ch, "Monthly revenue by country, EUR", y_fmt="#,##0", legend=True)
    ch.set_x_axis({"num_format": "mmm yyyy", "num_font": {"name": FONT, "size": 9}, "line": {"color": "#C9CED6"},
                   "text_axis": True})
    ch.set_y_axis({"min": 0, "num_format": "#,##0", "num_font": {"name": FONT, "size": 9, "color": "#5A5F66"},
                   "line": {"none": True}, "major_gridlines": {"visible": True, "line": {"color": "#E6E8EC"}}})
    ch.set_size({"width": 600, "height": 400})
    s.insert_chart(f"L{mh - 1}", ch)

    ch = wb.add_chart({"type": "bar"})
    ch.add_series({"name": "GM %", "categories": [L.MONTHLY, gf - 1, 0, gl - 2, 0],
                   "values": [L.MONTHLY, gf - 1, 4, gl - 2, 4], "fill": {"color": TEAL}, "gap": 50,
                   "data_labels": {"value": True, "num_format": "0.0%", "font": {"name": FONT, "size": 9}}})
    chart_style(ch, "Gross margin % by category (period)")
    ch.set_y_axis({"reverse": True, "num_font": {"name": FONT, "size": 9}, "line": {"color": "#C9CED6"}})
    ch.set_x_axis({"num_format": "0%", "min": 0, "num_font": {"name": FONT, "size": 9, "color": "#5A5F66"},
                   "major_gridlines": {"visible": True, "line": {"color": "#E6E8EC"}}, "line": {"none": True}})
    ch.set_size({"width": 600, "height": 290})
    s.insert_chart(f"L{mh2 - 1}", ch)

    s.set_column("A:A", 20)
    s.set_column("B:J", 12)
    s.set_column("K:K", 2)
    s.set_column("V:V", 14)
    s.set_column("W:AB", 11)
    s.write("V4", "PivotTable: revenue by month x country (built and refreshed by the macro)", section)
    s.set_landscape()
    s.set_paper(9)
    s.fit_to_pages(1, 1)
    s.print_area(f"A1:T{mh2 + len(cat_rows) + 8}")
    s.hide_gridlines(2)

    # ======================================================================
    # README
    # ======================================================================
    s = ws[L.README]
    s.set_column("A:A", 28)
    s.set_column("B:B", 110)
    s.write("A1", "Brand H Power Tools Portfolio Report", title)
    s.write("A2", "Portfolio project with fictional data: brand, products, competitors and all numbers are "
                  "invented.", subtitle)
    s.write("A4", "Last macro run", F(bold=True))
    s.write("B4", "not run yet: press Alt/Option+F8 and run RefreshAndExportReport", F(italic=True))
    rows = [
        ("WHAT IS WHERE", None),
        ("Products", "Raw product master (table tblProducts): sku, ean, name, category, launch_date, "
                     "list_price_eur, unit_cost_eur. Contains planted data errors on purpose."),
        ("Sales_Weekly", "Raw sales (table tblSales): week (Monday), country, sku, units, revenue_eur. "
                         "26 weeks, 4 countries."),
        ("Competitor_Prices", "Raw competitor price checks (table tblComp): sku, competitor, "
                              "competitor_price_eur, checked_on."),
        ("DQ_Checks", "One row per data-quality check with the number of violations and the list of SKUs; "
                      "row-level detail below. Input: OutlierFactor (C4)."),
        ("Price_Index", "Our list price / average competitor price, by SKU and by category. Red = above "
                        "market by more than PriceThreshold (C4); grey = list price is a data error."),
        ("Weekly_Report", "KPIs, revenue by week x country, countries, categories, top-10 SKUs, 4 charts and a "
                          "PivotTable. This sheet is exported to PDF by the macro."),
        ("Monthly_Report", "Revenue by month x country, gross margin by category and by category x month, "
                           "2 charts and a PivotTable."),
        ("Calc_SKU", "Helper: one row per unique SKU with attributes (XLOOKUP), units, revenue, COGS, margin "
                     "and revenue rank. Reports read from here."),
        ("", None),
        ("HOW TO UPDATE", None),
        ("1. New data", "Paste new rows directly under the last row of tblSales / tblProducts / tblComp. "
                        "The tables grow and every formula that uses tblX[column] picks the rows up."),
        ("2. Run the macro", "Developer > Macros (Option+F8 on Mac, Alt+F8 on Windows) > "
                             "RefreshAndExportReport. It refreshes all PivotTables, recalculates, writes "
                             "today's date into ReportDate and saves Weekly_Report as "
                             "exports/Weekly_Report_YYYY-MM-DD.pdf next to this file."),
        ("3. More products", "DQ_Checks row-level block, Calc_SKU and Price_Index have one row per record / "
                             "SKU: copy the last row down if the product master gets longer."),
        ("", None),
        ("INPUTS (blue on yellow)", None),
        ("OutlierFactor", "DQ_Checks!C4. Price outlier = list price > OutlierFactor x median list price of the "
                          "category. Median, because one wrong price pulls the average up and hides itself."),
        ("PriceThreshold", "Price_Index!C4. Index above 1 + threshold = 'Above market', below 1 - threshold = "
                           "'Below market'."),
        ("ReportDate", "Weekly_Report!C2. Written by the macro."),
        ("", None),
        ("DEFINITIONS", None),
        ("Price index", "Our list price / AVERAGE of the competitors' prices for the comparable product. "
                        "Category index = average of the SKU indexes in that category, excluding SKUs with a "
                        "data-error price or with no competitor price."),
        ("Gross margin", "Revenue - units x unit_cost_eur (standard cost from the product master)."),
        ("Week / month", "A week belongs to the month in which its Monday falls."),
        ("Formula rule", "Every number outside Products, Sales_Weekly and Competitor_Prices is a formula "
                         "(SUMIFS, COUNTIFS, AVERAGEIFS, XLOOKUP, ...). The only typed numbers are the three "
                         "inputs above. PivotTable cells are Excel's own pivot output."),
        ("Checked by", "check.py recalculates the key numbers with pandas and compares them with the values "
                       "saved in this file (see README.md in the repository)."),
    ]
    r = 6
    for a, b in rows:
        if b is None:
            s.write(f"A{r}", a, section)
        else:
            s.write(f"A{r}", a, F(bold=True, valign="top"))
            s.write(f"B{r}", b, wrap)
        r += 1
    s.hide_gridlines(2)

    # ======================================================================
    # VBA project
    # ======================================================================
    modules = {p.stem: p.read_text(encoding="ascii") for p in sorted(VBA_DIR.glob("*.bas"))}
    vba_bin = build_vba_project(modules, [f"Sheet{i}" for i in range(1, len(L.SHEETS) + 1)])
    wb.add_vba_project(io.BytesIO(vba_bin), is_stream=True)
    wb.close()
    return out


# --------------------------------------------------------------------------
APPLESCRIPT = r'''
on run argv
    set p to item 1 of argv
    with timeout of 600 seconds
        tell application "Microsoft Excel"
            open (POSIX file p)
            set wb to active workbook
            run VB macro "RefreshAndExportQuiet"
            set macroStatus to value of range "B4" of worksheet "README" of wb
            save wb
            close wb saving no
        end tell
    end timeout
    return macroStatus
end run
'''


def finalize_in_excel(path: Path) -> str:
    """Open in Excel for Mac, run the macro once, save. Returns the macro status line."""
    res = subprocess.run(["osascript", "-", str(path.resolve())], input=APPLESCRIPT, text=True,
                         capture_output=True, timeout=700)
    if res.returncode != 0:
        raise RuntimeError(res.stderr.strip())
    return res.stdout.strip()


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--out", type=Path, default=ROOT / L.WORKBOOK)
    ap.add_argument("--excel", action="store_true", help="run the macro in Excel for Mac and save")
    args = ap.parse_args()
    path = build(args.out)
    exports = path.parent / "exports"            # the macro saves the PDF here
    exports.mkdir(exist_ok=True)
    (exports / ".gitkeep").touch()
    print(f"written {path}")
    if args.excel:
        print(finalize_in_excel(path))


if __name__ == "__main__":
    main()
