# Power Tools Portfolio Report (Excel, VBA, Python)

A weekly and monthly portfolio report for **Brand H**, a fictional power tool brand selling in
Hungary, Romania, Serbia and Bulgaria. It covers what a product portfolio team does every week:
sales reporting, a price comparison with three competitors, and data-quality checks on the product
master. Brand, products, competitors and all numbers are invented.

| | |
|---|---|
| **Workbook** | [`portfolio_report.xlsm`](portfolio_report.xlsm): 9 sheets, Excel Tables, ~3,800 formulas (SUMIFS, COUNTIFS, AVERAGEIFS, XLOOKUP, FILTER, UNIQUE), 2 PivotTables, 8 charts |
| **Macro** | [`vba/RefreshAndExport.bas`](vba/RefreshAndExport.bas): refreshes the PivotTables, stamps the report date, saves Weekly_Report as a dated PDF ([sample](exports/)) |
| **Check** | [`check.py`](check.py) recalculates 242 numbers with pandas and compares them with the values Excel saved |
| **Tests** | [`tests/test_report.py`](tests/test_report.py): 5 tests, all passing |
| **Deck** | [`presentation/Brand_H_Portfolio_Review_H2_2026.pptx`](presentation/): 5 slides |

![Weekly_Report](docs/screenshots/weekly_report.png)

## Findings (June to November 2026, 26 weeks)

- **€1.78M revenue, 19.1k units, 37.9% gross margin.** The total is flat after seasonality
  (August dip, Black Friday week +39% on the week before).
- **Rotary hammers are priced 21% above the competitor average** (11 of 11 SKUs above +10%) and
  their unit sales fell 27% from June–July to October–November.
- **Batteries & chargers grow fastest** (+42% units) and carry the best margin (44.9%).
- **19 records in the product master need fixing**: 7 empty EAN, 4 duplicate SKUs,
  5 list prices 10× too high, 3 products without a category (€68k of revenue in no category report).

## Workbook

| Sheet | Contents |
|---|---|
| README | What is where, how to update, inputs, definitions, last macro run |
| Products | Raw product master, table `tblProducts` (84 records = 80 SKUs + 4 duplicates) |
| Sales_Weekly | Raw weekly sales, table `tblSales` (week, country, sku, units, revenue_eur) |
| Competitor_Prices | Raw price checks, table `tblComp` (Competitor A, B, C) |
| DQ_Checks | One row per check with the violation count and the list of SKUs, then one row per product record |
| Price_Index | Our price / average competitor price, by SKU and by category; red = more than 10% above market |
| Weekly_Report | KPIs, revenue by week × country, countries, categories, top-10 SKUs, 4 charts, PivotTable |
| Monthly_Report | Revenue by month × country, gross margin by category and by category × month, 2 charts, PivotTable |
| Calc_SKU | Helper: one row per unique SKU with XLOOKUP attributes, units, revenue, COGS, margin, rank |

**Formula rule.** Every number outside the three raw sheets is a formula. The only typed numbers
are three named inputs (blue on yellow): `OutlierFactor`, `PriceThreshold` and `ReportDate`.
A test enforces this.

| DQ_Checks | Price_Index |
|---|---|
| ![DQ_Checks](docs/screenshots/dq_checks.png) | ![Price_Index](docs/screenshots/price_index.png) |

![Monthly_Report](docs/screenshots/monthly_report.png)

### Data-quality checks

| Check | Rule | Excel formula | Found |
|---|---|---|---|
| Empty EAN | `ean` is blank | `COUNTBLANK(tblProducts[ean])` | 7 |
| Duplicate SKU | extra records that repeat a SKU | `ROWS(tblProducts[sku]) - COUNTA(UNIQUE(tblProducts[sku]))` | 4 |
| Price outlier | list price > 3 × median list price of its category | row-level `MEDIAN(IF(...))`, then `SUM` | 5 |
| Missing category | `category` is blank | `COUNTBLANK(tblProducts[category])` | 3 |

The SKU lists next to the counts use `TEXTJOIN(", ", TRUE, FILTER(...))`. The outlier rule uses the
median, not the average: one price that is 10× too high raises the category average a lot and
partly hides itself, while the median barely moves.

### Price index

`price index = our list price / AVERAGE(competitor prices for the comparable product)`

The category index is the average of the SKU indexes in the category. SKUs with no competitor price
or with a list price flagged on DQ_Checks are left out, because one data error would distort the
whole category. The average is used rather than the minimum competitor price: the minimum is often
a promotion or a budget brand, and it makes every product look overpriced.

## Macro: RefreshAndExport

`RefreshAndExportReport` (Developer > Macros, Option+F8 on Mac):

1. builds the two PivotTables from `tblSales` if they are missing;
2. refreshes every PivotCache and PivotTable;
3. recalculates all formulas;
4. writes today's date into `ReportDate` on Weekly_Report;
5. exports Weekly_Report to `exports/Weekly_Report_YYYY-MM-DD.pdf`;
6. writes a status line to the README sheet.

It runs in Excel for Mac (it asks once for access to the folder, as the macOS sandbox requires)
and in Excel for Windows. `RefreshAndExportQuiet` does the same without message boxes for automation.

## How it is built

```
generate.py          synthetic data, fixed seed -> data/*.csv + data/seeded_defects.json
build_workbook.py    CSV -> portfolio_report.xlsm (XlsxWriter: tables, formulas, formats, charts)
  tools/vba_project.py   writes vbaProject.bin (MS-OVBA + compound file) from vba/*.bas
  --excel                opens the file in Excel for Mac, runs the macro, saves (values + PivotTables)
check.py             pandas recalculation vs values saved by Excel
build_presentation.py  5-slide deck, numbers computed from the same data
layout.py            cell addresses shared by the builder and the checker
```

XlsxWriter can only embed an existing `vbaProject.bin`, so `tools/vba_project.py` writes one
from the `.bas` source. Excel compiles the module on first open and saves it in its own format.

## Run it

```bash
python3 -m venv .venv && source .venv/bin/activate
pip install -r requirements.txt
python generate.py                   # data/
python build_workbook.py --excel     # portfolio_report.xlsm (needs Excel for Mac; without --excel the file has formulas but no saved values)
python check.py                      # Excel vs pandas
pytest -q                            # 5 tests
python build_presentation.py         # presentation/
```

`check.py` output on the committed workbook:

```
check                      compared  mismatches
weekly total                     26           0
weekly x country                104           0
monthly total                     6           0
period                            1           0
DQ count                          4           0
DQ SKUs                           4           0
price index category              8           0
price index SKU                  80           0
GM % category                     7           0
PivotTable grand total            2           0

RESULT: OK, Excel and pandas agree (242 values compared)
```

Tests: `test_generator_is_deterministic`, `test_dq_counts_match_seeded_defects`,
`test_price_index_matches_excel`, `test_weekly_totals_match_excel`,
`test_no_pasted_values_outside_raw_sheets`.

## Notes

- Built and tested in Excel for Mac (Microsoft 365). XLOOKUP, FILTER and UNIQUE need Excel 2021 or 365.
- Power BI Desktop is Windows-only, so it is not part of this project. The three tables are ready to load into a dashboard.
- All data is synthetic. Product names and EAN codes (20-29 restricted range) do not belong to any real company.
