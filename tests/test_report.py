"""Acceptance tests for the Power Tools Portfolio Report."""
import hashlib
import json
import re

import openpyxl
from openpyxl.utils import range_boundaries
from openpyxl.worksheet.formula import ArrayFormula

import generate
import layout as L

SEEDED = {"Empty EAN": "empty_ean", "Duplicate SKU": "duplicate_sku",
          "Price outlier": "price_outlier", "Missing category": "missing_category"}


def _digest(folder):
    return {p.name: hashlib.sha256(p.read_bytes()).hexdigest() for p in sorted(folder.iterdir())}


def test_generator_is_deterministic(tmp_path, root):
    a, b = tmp_path / "a", tmp_path / "b"
    generate.generate(a)
    generate.generate(b)
    assert _digest(a) == _digest(b), "two runs with the same seed must give identical files"
    # and the data the workbook was built from is exactly what the generator produces
    assert _digest(a) == _digest(root / "data")


def test_dq_counts_match_seeded_defects(root, comparison):
    _, excel, pdx = comparison
    seeded = json.loads((root / "data" / "seeded_defects.json").read_text())
    assert seeded["counts"] == {"empty_ean": 7, "duplicate_sku": 4, "price_outlier": 5, "missing_category": 3}
    for check_name, key in SEEDED.items():
        assert excel["dq_count"][check_name] == len(seeded[key]), check_name
        assert excel["dq_skus"][check_name] == sorted(seeded[key]), check_name
        assert pdx["dq_skus"][check_name] == sorted(seeded[key]), check_name


def test_price_index_matches_excel(comparison):
    rows, excel, _ = comparison
    pi_rows = [r for r in rows if r.group.startswith("price index")]
    assert len(pi_rows) > 80
    bad = [r for r in pi_rows if not r.ok]
    assert not bad, bad[:5]
    assert excel["pi_category"]["All categories"] is not None


def test_weekly_totals_match_excel(comparison):
    rows, excel, pdx = comparison
    weekly = [r for r in rows if r.group in ("weekly total", "weekly x country", "monthly total", "period",
                                            "PivotTable grand total")]
    assert len([r for r in weekly if r.group == "weekly total"]) == L.WK_N
    bad = [r for r in weekly if not r.ok]
    assert not bad, bad[:5]
    assert abs(sum(excel["weekly_total"].values()) - pdx["period_revenue"]) < 0.01


NUMBER_LIKE = re.compile(r"^\s*[-+]?[\d\s.,]+%?\s*$")


def test_no_pasted_values_outside_raw_sheets(workbook):
    wb = openpyxl.load_workbook(workbook)            # formulas, not values
    allowed = {(sheet, cell) for sheet, cell, _ in L.INPUT_NAMES.values()}
    for name, (sheet, cell, _) in L.INPUT_NAMES.items():
        dn = wb.defined_names[name]
        assert cell in dn.attr_text.replace("$", ""), name

    offenders, n_formulas = [], 0
    for ws in wb.worksheets:
        if ws.title in L.RAW_SHEETS:
            continue
        pivot_cells = set()
        for pt in ws._pivots:                        # PivotTable output is Excel's, not typed
            c1, r1, c2, r2 = range_boundaries(pt.location.ref)
            pivot_cells |= {(r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)}
        for row in ws.iter_rows():
            for cell in row:
                v = cell.value
                if v is None or (cell.row, cell.column) in pivot_cells:
                    continue
                if isinstance(v, ArrayFormula) or (isinstance(v, str) and v.startswith("=")):
                    n_formulas += 1
                    continue
                if isinstance(v, str) and not NUMBER_LIKE.match(v):
                    continue                          # a label
                if (ws.title, cell.coordinate) not in allowed:
                    offenders.append(f"{ws.title}!{cell.coordinate}={v!r}")
    assert not offenders, f"typed values outside raw sheets: {offenders[:10]}"
    assert n_formulas > 1000
