"""Recalculate the key numbers with pandas and compare them with Excel.

Excel's results are read from the values Excel saved in portfolio_report.xlsm
(openpyxl, data_only=True); nothing is recalculated in Python on the Excel side.
pandas works from the CSV files in ./data, independently of any formula.

Compared:
  * revenue per week (total and per country) and per month;
  * data-quality violations per check (count and SKU list);
  * price index per category and per SKU;
  * gross margin per category;
  * PivotTable grand totals.

    python check.py [--workbook FILE] [--data DIR]
Exit code 0 when everything matches, 1 otherwise.
"""
from __future__ import annotations

import argparse
import sys
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path

import openpyxl
import pandas as pd
from openpyxl.utils import range_boundaries

import layout as L

ROOT = Path(__file__).parent
MONEY_TOL = 0.01      # EUR
RATIO_TOL = 1e-6


# --------------------------------------------------------------------------
# Excel side: read saved values
# --------------------------------------------------------------------------
def _d(v) -> date:
    return v.date() if isinstance(v, datetime) else v


def _split(cell_text) -> list[str]:
    if not cell_text or cell_text == "-":
        return []
    return sorted(s.strip() for s in str(cell_text).split(","))


def read_excel(path: Path) -> dict:
    wb = openpyxl.load_workbook(path, data_only=True)
    out: dict = {}

    ws = wb[L.WEEKLY]
    weekly, weekly_cc = {}, {}
    for r in range(L.WK_FIRST, L.WK_FIRST + L.WK_N):
        wk = _d(ws[f"B{r}"].value)
        weekly[wk] = ws[f"G{r}"].value
        for j, cc in enumerate(L.COUNTRIES):
            weekly_cc[(wk, cc)] = ws.cell(r, 3 + j).value
    out["weekly_total"] = weekly
    out["weekly_country"] = weekly_cc
    out["period_revenue"] = ws[f"A{L.WK_KPI_ROW}"].value

    ws = wb[L.MONTHLY]
    out["monthly_total"] = {_d(ws[f"A{r}"].value): ws[f"F{r}"].value
                            for r in range(L.MO_FIRST, L.MO_FIRST + L.MO_N)}
    cats = L.CATEGORIES + [L.NO_CATEGORY]
    out["gm_pct_category"] = {ws[f"A{r}"].value: ws[f"E{r}"].value
                              for r in range(L.MO_MARGIN_HEADER + 1, L.MO_MARGIN_HEADER + 1 + len(cats))}

    ws = wb[L.DQ]
    out["outlier_factor"] = ws[L.INPUT_NAMES["OutlierFactor"][1]].value
    out["dq_count"], out["dq_skus"] = {}, {}
    for i, name in enumerate(L.DQ_CHECKS):
        r = L.DQ_SUMMARY_FIRST + i
        assert ws[f"A{r}"].value == name, (ws[f"A{r}"].value, name)
        out["dq_count"][name] = ws[f"{L.DQ_COUNT_COL}{r}"].value
        out["dq_skus"][name] = _split(ws[f"{L.DQ_LIST_COL}{r}"].value)

    ws = wb[L.PRICE]
    out["price_threshold"] = ws[L.INPUT_NAMES["PriceThreshold"][1]].value
    out["pi_category"] = {}
    for i in range(len(cats) + 1):
        r = L.PI_SUMMARY_FIRST + i
        out["pi_category"][ws[f"A{r}"].value] = ws[f"C{r}"].value
    out["pi_sku"] = {}
    r = L.PI_SKU_FIRST
    while ws[f"B{r}"].value:
        out["pi_sku"][ws[f"B{r}"].value] = ws[f"L{r}"].value
        r += 1

    out["pivot_grand_total"] = {}
    for sheet in (L.WEEKLY, L.MONTHLY):
        for pt in wb[sheet]._pivots:
            _, _, max_col, max_row = range_boundaries(pt.location.ref)
            out["pivot_grand_total"][pt.name] = wb[sheet].cell(max_row, max_col).value
    return out


# --------------------------------------------------------------------------
# pandas side: independent calculation from the CSV files
# --------------------------------------------------------------------------
def load_data(data_dir: Path) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    products = pd.read_csv(data_dir / "products.csv", dtype={"ean": str})
    sales = pd.read_csv(data_dir / "sales_weekly.csv", parse_dates=["week"])
    comp = pd.read_csv(data_dir / "competitor_prices.csv", parse_dates=["checked_on"])
    return products, sales, comp


def dq_pandas(products: pd.DataFrame, outlier_factor: float) -> dict[str, list[str]]:
    p = products
    median = p.groupby("category")["list_price_eur"].transform("median")   # NaN for no category
    outlier = p["category"].notna() & (p["list_price_eur"] > outlier_factor * median)
    return {
        "Empty EAN": sorted(p.loc[p["ean"].isna(), "sku"]),
        "Duplicate SKU": sorted(p.loc[p["sku"].duplicated(), "sku"].unique()),
        "Price outlier": sorted(p.loc[outlier, "sku"]),
        "Missing category": sorted(p.loc[p["category"].isna(), "sku"]),
    }


def sku_master(products: pd.DataFrame) -> pd.DataFrame:
    m = products.drop_duplicates("sku", keep="first").copy()        # first record wins, like XLOOKUP
    m["category"] = m["category"].fillna(L.NO_CATEGORY)
    return m.set_index("sku")


def price_index_pandas(products: pd.DataFrame, comp: pd.DataFrame, outlier_skus: list[str]) -> tuple[dict, dict]:
    m = sku_master(products)
    avg = comp.groupby("sku")["competitor_price_eur"].mean()
    m["index"] = m["list_price_eur"] / avg.reindex(m.index)
    m["included"] = m["index"].notna() & ~m.index.isin(outlier_skus)
    inc = m[m["included"]]
    by_cat = {c: (inc.loc[inc["category"] == c, "index"].mean() if (inc["category"] == c).any() else None)
              for c in L.CATEGORIES + [L.NO_CATEGORY]}
    by_cat["All categories"] = inc["index"].mean()
    return by_cat, m["index"].to_dict()


def sales_pandas(products: pd.DataFrame, sales: pd.DataFrame) -> dict:
    s = sales.copy()
    s["week"] = s["week"].dt.date
    weekly = s.groupby("week")["revenue_eur"].sum().to_dict()
    weekly_cc = s.groupby(["week", "country"])["revenue_eur"].sum().to_dict()
    s["month"] = [date(w.year, w.month, 1) for w in s["week"]]
    monthly = s.groupby("month")["revenue_eur"].sum().to_dict()

    m = sku_master(products)
    per_sku = s.groupby("sku")[["units", "revenue_eur"]].sum()
    per_sku["cogs"] = per_sku["units"] * m["unit_cost_eur"].reindex(per_sku.index)
    per_sku["category"] = m["category"].reindex(per_sku.index)
    g = per_sku.groupby("category")[["revenue_eur", "cogs"]].sum()
    gm = ((g["revenue_eur"] - g["cogs"]) / g["revenue_eur"]).to_dict()
    return {"weekly_total": weekly, "weekly_country": weekly_cc, "monthly_total": monthly,
            "gm_pct_category": gm, "period_revenue": s["revenue_eur"].sum()}


def compute_pandas(data_dir: Path, outlier_factor: float) -> dict:
    products, sales, comp = load_data(data_dir)
    dq = dq_pandas(products, outlier_factor)
    pi_cat, pi_sku = price_index_pandas(products, comp, dq["Price outlier"])
    out = sales_pandas(products, sales)
    out.update(dq_skus=dq, dq_count={k: len(v) for k, v in dq.items()}, pi_category=pi_cat, pi_sku=pi_sku)
    return out


# --------------------------------------------------------------------------
# comparison
# --------------------------------------------------------------------------
@dataclass
class Row:
    group: str
    key: str
    excel: object
    pandas: object
    ok: bool


def _num_equal(a, b, tol) -> bool:
    if a in (None, "") or b is None or (isinstance(b, float) and pd.isna(b)):
        return a in (None, "") and (b is None or (isinstance(b, float) and pd.isna(b)))
    return abs(float(a) - float(b)) <= tol


def compare(excel: dict, pdx: dict) -> list[Row]:
    rows: list[Row] = []

    def num(group, key, a, b, tol):
        rows.append(Row(group, str(key), a, b, _num_equal(a, b, tol)))

    for wk, v in sorted(pdx["weekly_total"].items()):
        num("weekly total", wk, excel["weekly_total"].get(wk), v, MONEY_TOL)
    for k, v in sorted(pdx["weekly_country"].items()):
        num("weekly x country", f"{k[0]} {k[1]}", excel["weekly_country"].get(k), v, MONEY_TOL)
    for m, v in sorted(pdx["monthly_total"].items()):
        num("monthly total", m.strftime("%Y-%m"), excel["monthly_total"].get(m), v, MONEY_TOL)
    num("period", "revenue", excel["period_revenue"], pdx["period_revenue"], MONEY_TOL)
    for name, v in pdx["dq_count"].items():
        num("DQ count", name, excel["dq_count"].get(name), v, 0)
        rows.append(Row("DQ SKUs", name, ", ".join(excel["dq_skus"].get(name, [])), ", ".join(pdx["dq_skus"][name]),
                        excel["dq_skus"].get(name) == pdx["dq_skus"][name]))
    for cat, v in pdx["pi_category"].items():
        num("price index category", cat, excel["pi_category"].get(cat), v, RATIO_TOL)
    for sku, v in pdx["pi_sku"].items():
        num("price index SKU", sku, excel["pi_sku"].get(sku), v, RATIO_TOL)
    for cat, v in pdx["gm_pct_category"].items():
        num("GM % category", cat, excel["gm_pct_category"].get(cat), v, RATIO_TOL)
    for name, v in excel.get("pivot_grand_total", {}).items():
        num("PivotTable grand total", name, v, pdx["period_revenue"], MONEY_TOL)
    if not excel.get("pivot_grand_total"):
        rows.append(Row("PivotTable grand total", "-", "no PivotTable found", "", False))
    return rows


def run(workbook: Path, data_dir: Path) -> tuple[list[Row], dict, dict]:
    excel = read_excel(workbook)
    pdx = compute_pandas(data_dir, excel["outlier_factor"])
    return compare(excel, pdx), excel, pdx


def _fmt(v) -> str:
    if isinstance(v, float):
        return f"{v:,.4f}" if abs(v) < 10 else f"{v:,.2f}"
    return "" if v is None else str(v)


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--workbook", type=Path, default=ROOT / L.WORKBOOK)
    ap.add_argument("--data", type=Path, default=ROOT / "data")
    ap.add_argument("-v", "--verbose", action="store_true", help="print every compared value")
    args = ap.parse_args()

    rows, excel, pdx = run(args.workbook, args.data)
    groups: dict[str, list[Row]] = {}
    for r in rows:
        groups.setdefault(r.group, []).append(r)

    print(f"Excel file : {args.workbook.name}\npandas data: {args.data}\n")
    print(f"{'check':<26}{'compared':>9}{'mismatches':>12}")
    for g, rs in groups.items():
        bad = sum(not r.ok for r in rs)
        print(f"{g:<26}{len(rs):>9}{bad:>12}")
    print()
    print("DQ violations (Excel / pandas):",
          ", ".join(f"{k} {excel['dq_count'][k]}/{pdx['dq_count'][k]}" for k in L.DQ_CHECKS))
    print("Price index by category (Excel / pandas):")
    for cat, v in pdx["pi_category"].items():
        print(f"  {cat:<22} {_fmt(excel['pi_category'].get(cat)):>8} / {_fmt(v)}")
    bad = [r for r in rows if not r.ok]
    if args.verbose or bad:
        print("\nDetails:" if args.verbose else "\nMismatches:")
        for r in (rows if args.verbose else bad):
            print(f"  [{'ok' if r.ok else 'XX'}] {r.group} | {r.key} | excel={_fmt(r.excel)} | pandas={_fmt(r.pandas)}")
    print(f"\nRESULT: {'OK, Excel and pandas agree' if not bad else f'{len(bad)} MISMATCHES'} "
          f"({len(rows)} values compared)")
    return 0 if not bad else 1


if __name__ == "__main__":
    sys.exit(main())
