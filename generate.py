"""Generate the synthetic dataset for the Power Tools Portfolio Report.

Brand H is a fictional power tool brand selling in four South-East European
countries. All names, prices and volumes are invented.

Outputs (in ./data by default):
  products.csv           product master, 80 SKUs + 4 duplicate records
  sales_weekly.csv       26 weeks x 4 countries x SKU
  competitor_prices.csv  prices of three fictional competitors
  seeded_defects.json    the data-quality defects planted on purpose

Run:  python generate.py [--out DIR]
The seed is fixed, so two runs produce byte-identical files.
"""
from __future__ import annotations

import argparse
import csv
import json
from datetime import date, timedelta
from pathlib import Path

import numpy as np

SEED = 20261214
FIRST_WEEK = date(2026, 6, 1)          # Monday; 26 weeks run to 29 Nov 2026
N_WEEKS = 26
COUNTRIES = ["HU", "RO", "RS", "BG"]
COUNTRY_WEIGHT = {"HU": 0.30, "RO": 0.34, "RS": 0.15, "BG": 0.21}
COUNTRY_NET_PRICE = {"HU": 0.96, "RO": 0.94, "RS": 0.91, "BG": 0.93}   # net / list
COMPETITORS = {"Competitor A": 1.04, "Competitor B": 0.98, "Competitor C": 0.91}
PRICE_CHECK_DAYS = (date(2026, 11, 16), date(2026, 11, 27))

# name, n SKUs, list price range, unit cost share, demand, half-year trend, our price vs market
CATEGORIES = {
    "Drills":               dict(n=14, price=(69, 189), cost=0.60, demand=1.00, trend=0.00, position=0.99,
                                 code="HD", noun="Impact Drill"),
    "Drill Drivers":        dict(n=16, price=(59, 169), cost=0.57, demand=1.25, trend=0.06, position=1.03,
                                 code="HDD", noun="Cordless Drill Driver"),
    "Angle Grinders":       dict(n=14, price=(49, 149), cost=0.64, demand=1.10, trend=0.02, position=0.96,
                                 code="HAG", noun="Angle Grinder"),
    "Rotary Hammers":       dict(n=12, price=(139, 389), cost=0.58, demand=0.55, trend=-0.22, position=1.15,
                                 code="HRH", noun="SDS-plus Rotary Hammer"),
    "Jigsaws":              dict(n=10, price=(69, 199), cost=0.61, demand=0.60, trend=-0.03, position=1.04,
                                 code="HJS", noun="Jigsaw"),
    "Batteries & Chargers": dict(n=14, price=(39, 119), cost=0.52, demand=1.35, trend=0.28, position=1.07,
                                 code="HB", noun="Battery Pack"),
}

# Planted data-quality defects (disjoint sets of SKUs)
N_EMPTY_EAN, N_DUPLICATE_SKU, N_PRICE_OUTLIER, N_NO_CATEGORY = 7, 4, 5, 3


def ean13(rng: np.random.Generator) -> str:
    """Valid EAN-13 in the 20-29 'restricted circulation' range (never a real product)."""
    body = "2" + "".join(str(d) for d in rng.integers(0, 10, 11))
    total = sum(int(d) * (3 if i % 2 else 1) for i, d in enumerate(body))
    return body + str((10 - total % 10) % 10)


def season(week_idx: int) -> float:
    """Construction season: strong June-July, August holidays, autumn fade."""
    month_factor = {6: 1.12, 7: 1.08, 8: 0.90, 9: 1.04, 10: 0.97, 11: 0.88}
    wk = FIRST_WEEK + timedelta(weeks=week_idx)
    return month_factor[wk.month]


def product_name(cat: str, spec: dict, i: int, price: float) -> str:
    code, noun = spec["code"], spec["noun"]
    if cat == "Batteries & Chargers":
        variants = ["18V 2.0Ah Battery Pack", "18V 4.0Ah Battery Pack", "18V 5.0Ah ProCore Battery",
                    "12V 3.0Ah Battery Pack", "18V Fast Charger", "12V Compact Charger",
                    "18V Starter Kit 2x4.0Ah + Charger", "18V 8.0Ah ProCore Battery"]
        return f"{code} {variants[i % len(variants)]}" + (f" Gen{2 + i // len(variants)}" if i >= len(variants) else "")
    volt = ["12V", "18V", "18V", "36V"][i % 4] if cat in ("Drill Drivers", "Rotary Hammers", "Jigsaws") else ""
    size = {"Drills": ["650-13", "750-13", "850-16", "1100-16"], "Angle Grinders": ["115-750", "125-900",
            "125-1200", "150-1500", "230-2200"], "Rotary Hammers": ["2-20", "2-24", "2-26", "3-28"],
            "Jigsaws": ["550", "650", "750"], "Drill Drivers": ["30", "45", "60", "85"]}[cat]
    model = f"{volt}-{size[i % len(size)]}" if volt else size[i % len(size)]
    tier = ["Compact", "Professional", "Heavy Duty", "Brushless"][(i // len(size)) % 4]
    return f"{code} {model} {tier} {noun}"


def generate(out_dir: Path) -> dict:
    rng = np.random.default_rng(SEED)
    out_dir.mkdir(parents=True, exist_ok=True)

    # ---------------- product master ----------------
    products = []
    seq = 0
    for cat, spec in CATEGORIES.items():
        lo, hi = spec["price"]
        prices = np.sort(rng.uniform(lo, hi, spec["n"]))
        for i, raw_price in enumerate(prices):
            seq += 1
            price = float(np.floor(raw_price)) + 0.99
            launch = date(2019, 1, 7) + timedelta(days=int(rng.integers(0, 2700)))
            if rng.random() < 0.10:                       # a few launches inside the period
                launch = FIRST_WEEK + timedelta(weeks=int(rng.integers(4, 18)))
            products.append(dict(
                sku=f"H-{100000 + seq * 7:06d}",
                ean=ean13(rng),
                name=product_name(cat, spec, i, price),
                category=cat,
                launch_date=launch,
                list_price_eur=round(price, 2),
                unit_cost_eur=round(price * spec["cost"] * rng.uniform(0.95, 1.05), 2),
                true_price=price,
                true_cat=cat,
            ))

    # choose disjoint defect SKUs
    idx = rng.permutation(len(products))
    cursor = 0

    def take(n):
        nonlocal cursor
        picked = [int(i) for i in idx[cursor:cursor + n]]
        cursor += n
        return picked

    empty_ean = take(N_EMPTY_EAN)
    dup_src = take(N_DUPLICATE_SKU)
    no_cat = take(N_NO_CATEGORY)
    # one price outlier per category (5 of the 6), not overlapping other defects
    used = set(empty_ean + dup_src + no_cat)
    outliers = []
    for cat in list(CATEGORIES)[:N_PRICE_OUTLIER]:
        pool = [i for i in idx if products[i]["category"] == cat and i not in used]
        outliers.append(int(pool[0]))
        used.add(int(pool[0]))

    for i in empty_ean:
        products[i]["ean"] = ""
    for i in no_cat:
        products[i]["category"] = ""
    for i in outliers:                                   # typo: extra digit in the master price
        products[i]["list_price_eur"] = round(products[i]["true_price"] * 10, 2)

    rows = [dict(p) for p in products]
    for k, i in enumerate(dup_src):                       # re-keyed old listing of the same SKU
        dup = dict(products[i])
        dup["name"] = dup["name"] + " (old listing)"
        dup["list_price_eur"] = round(dup["true_price"] * 0.95, 2)
        rows.insert(min(len(rows), i + 9 + 5 * k), dup)   # somewhere further down the list

    with open(out_dir / "products.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f, lineterminator="\n")
        w.writerow(["sku", "ean", "name", "category", "launch_date", "list_price_eur", "unit_cost_eur"])
        for r in rows:
            w.writerow([r["sku"], r["ean"], r["name"], r["category"], r["launch_date"].isoformat(),
                        f"{r['list_price_eur']:.2f}", f"{r['unit_cost_eur']:.2f}"])

    # ---------------- weekly sales ----------------
    sku_base = {}
    for p in products:
        p["_spec"] = CATEGORIES[p["true_cat"]]
        sku_base[p["sku"]] = 260.0 * p["_spec"]["demand"] / (p["true_price"] ** 0.75) * rng.lognormal(0, 0.35)

    with open(out_dir / "sales_weekly.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f, lineterminator="\n")
        w.writerow(["week", "country", "sku", "units", "revenue_eur"])
        for wk in range(N_WEEKS):
            week = FIRST_WEEK + timedelta(weeks=wk)
            promo = 0.15 if week == date(2026, 11, 23) else 0.0     # Black Friday week: -15%, +60% volume
            promo_lift = 1.6 if promo else 1.0
            for country in COUNTRIES:
                for p in products:
                    if p["launch_date"] > week + timedelta(days=6):
                        continue
                    spec = p["_spec"]
                    weeks_live = (week - p["launch_date"]).days / 7
                    ramp = min(1.0, 0.35 + weeks_live / 8) if weeks_live < 8 else 1.0
                    trend = 1 + spec["trend"] * wk / (N_WEEKS - 1)
                    lam = sku_base[p["sku"]] * COUNTRY_WEIGHT[country] * season(wk) * trend * ramp * promo_lift
                    units = int(rng.poisson(lam))
                    if units == 0:
                        continue
                    net = p["true_price"] * COUNTRY_NET_PRICE[country] * (1 - promo) * rng.uniform(0.985, 1.015)
                    w.writerow([week.isoformat(), country, p["sku"], units, f"{units * net:.2f}"])

    # ---------------- competitor prices ----------------
    with open(out_dir / "competitor_prices.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f, lineterminator="\n")
        w.writerow(["sku", "competitor", "competitor_price_eur", "checked_on"])
        span = (PRICE_CHECK_DAYS[1] - PRICE_CHECK_DAYS[0]).days
        for n, p in enumerate(products):
            market = p["true_price"] / p["_spec"]["position"]
            present = [c for c in COMPETITORS if rng.random() < 0.85]
            if n % 37 == 5:                          # a couple of SKUs with no comparable product
                present = []
            for comp in present:
                price = market * COMPETITORS[comp] * rng.normal(1, 0.06)
                price = max(9.99, round(price) - 0.01)
                checked = PRICE_CHECK_DAYS[0] + timedelta(days=int(rng.integers(0, span + 1)))
                w.writerow([p["sku"], comp, f"{price:.2f}", checked.isoformat()])

    defects = {
        "empty_ean": sorted(products[i]["sku"] for i in empty_ean),
        "duplicate_sku": sorted(products[i]["sku"] for i in dup_src),
        "price_outlier": sorted(products[i]["sku"] for i in outliers),
        "missing_category": sorted(products[i]["sku"] for i in no_cat),
    }
    defects["counts"] = {k: len(v) for k, v in defects.items()}
    (out_dir / "seeded_defects.json").write_text(json.dumps(defects, indent=2) + "\n", encoding="utf-8")
    return defects


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--out", type=Path, default=Path(__file__).parent / "data")
    args = ap.parse_args()
    d = generate(args.out)
    print(f"data written to {args.out}  seeded defects: {d['counts']}")


if __name__ == "__main__":
    main()
