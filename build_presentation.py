"""Build the 5-slide portfolio review deck (presentation/*.pptx).

Every number on the slides is computed here from ./data with the same pandas
code check.py uses, and check.py proves those numbers equal the Excel report.

    python build_presentation.py
"""
from __future__ import annotations

from pathlib import Path

import pandas as pd
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION, XL_TICK_LABEL_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

import check
import layout as L

ROOT = Path(__file__).parent
OUT = ROOT / "presentation" / "Brand_H_Portfolio_Review_H2_2026.pptx"

NAVY = RGBColor(0x1F, 0x3A, 0x5F)
TEAL = RGBColor(0x2A, 0x9D, 0x8F)
AMBER = RGBColor(0xE0, 0xA0, 0x40)
RED = RGBColor(0xC0, 0x39, 0x2B)
INK = RGBColor(0x22, 0x26, 0x2E)
MUTED = RGBColor(0x5A, 0x5F, 0x66)
PALE = RGBColor(0xF1, 0xF4, 0xF8)
LINE = RGBColor(0xD5, 0xDA, 0xE1)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
FONT = "Arial"


# --------------------------------------------------------------------------
# numbers
# --------------------------------------------------------------------------
def numbers() -> dict:
    products, sales, comp = check.load_data(ROOT / "data")
    m = check.sku_master(products)
    s = sales.copy()
    s["category"] = s["sku"].map(m["category"])
    s["cost"] = s["units"] * s["sku"].map(m["unit_cost_eur"])
    s["wk"] = (s["week"] - s["week"].min()).dt.days // 7 + 1

    weekly = s.groupby("week")["revenue_eur"].sum()
    revenue = s["revenue_eur"].sum()
    gm = 1 - s["cost"].sum() / revenue
    by_cat = s.groupby("category").agg(revenue=("revenue_eur", "sum"), units=("units", "sum"),
                                       cost=("cost", "sum"))
    by_cat["share"] = by_cat["revenue"] / revenue
    by_cat["gm"] = 1 - by_cat["cost"] / by_cat["revenue"]
    early, late = s[s["wk"] <= 8], s[(s["wk"] >= 18) & (s["wk"] <= 25)]   # Jun-Jul vs Oct-Nov, before Black Friday
    by_cat["units_trend"] = late.groupby("category")["units"].sum() / early.groupby("category")["units"].sum() - 1
    by_cat["rev_trend"] = (late.groupby("category")["revenue_eur"].sum()
                           / early.groupby("category")["revenue_eur"].sum() - 1)
    by_country = s.groupby("country")["revenue_eur"].sum() / revenue

    dq = check.dq_pandas(products, L.INPUT_NAMES["OutlierFactor"][2])
    pi_cat, pi_sku = check.price_index_pandas(products, comp, dq["Price outlier"])
    mm = m.copy()
    mm["index"] = pd.Series(pi_sku)
    mm["included"] = mm["index"].notna() & ~mm.index.isin(dq["Price outlier"])
    inc = mm[mm["included"]]
    above = inc[inc["index"] > 1 + L.INPUT_NAMES["PriceThreshold"][2]]

    outlier_rows = products[products["sku"].isin(dq["Price outlier"])].copy()
    med = products.groupby("category")["list_price_eur"].median()
    outlier_rows["ratio"] = outlier_rows["list_price_eur"] / outlier_rows["category"].map(med)
    worst = outlier_rows.sort_values("ratio", ascending=False).iloc[0]
    nocat_rev = s.loc[s["sku"].isin(dq["Missing category"]), "revenue_eur"].sum()
    rank = s.groupby("sku")["revenue_eur"].sum().rank(ascending=False)
    best_nocat_rank = int(rank[dq["Missing category"]].min())

    last, prev = weekly.iloc[-1], weekly.iloc[-2]
    return dict(
        weekly=weekly, revenue=revenue, units=int(s["units"].sum()), gm=gm, by_cat=by_cat,
        by_country=by_country, bf_wow=last / prev - 1, last_week=weekly.index[-1],
        aug_drop=weekly.iloc[9] / weekly.iloc[8] - 1,
        dq=dq, pi_cat=pi_cat, n_compared=int(inc.shape[0]), n_above=int(above.shape[0]),
        above_by_cat=above.groupby("category").size(), n_cat_compared=inc.groupby("category").size(),
        worst_outlier=worst, worst_median=med[worst["category"]], nocat_rev=nocat_rev,
        best_nocat_rank=best_nocat_rank,
    )


# --------------------------------------------------------------------------
# drawing helpers
# --------------------------------------------------------------------------
def text(slide, x, y, w, h, runs, size=14, color=INK, bold=False, align=PP_ALIGN.LEFT,
         anchor=MSO_ANCHOR.TOP, name=None, spacing_after=0):
    """runs: str | list[str | (str, dict)] | list of paragraphs (list of lists)."""
    box = slide.shapes.add_textbox(x, y, w, h)
    if name:
        box.name = name
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    paragraphs = runs if isinstance(runs, list) and runs and isinstance(runs[0], list) else [runs]
    for i, para in enumerate(paragraphs):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(spacing_after)
        for run in (para if isinstance(para, list) else [para]):
            t, opts = (run, {}) if isinstance(run, str) else run
            r = p.add_run()
            r.text = t
            f = r.font
            f.name = FONT
            f.size = Pt(opts.get("size", size))
            f.bold = opts.get("bold", bold)
            f.italic = opts.get("italic", False)
            f.color.rgb = opts.get("color", color)
    return box


def rect(slide, x, y, w, h, fill, name=None, shape=MSO_SHAPE.RECTANGLE):
    shp = slide.shapes.add_shape(shape, x, y, w, h)
    shp.fill.solid()
    shp.fill.fore_color.rgb = fill
    shp.line.fill.background()
    shp.shadow.inherit = False
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        shp.adjustments[0] = 0.06
    if name:
        shp.name = name
    return shp


def circle_num(slide, x, y, n, fill=NAVY, d=Inches(0.5)):
    c = slide.shapes.add_shape(MSO_SHAPE.OVAL, x, y, d, d)
    c.fill.solid()
    c.fill.fore_color.rgb = fill
    c.line.fill.background()
    c.shadow.inherit = False
    tf = c.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = str(n)
    r.font.name, r.font.size, r.font.bold, r.font.color.rgb = FONT, Pt(16), True, WHITE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    return c


def header(slide, kicker, title, page):
    text(slide, Inches(0.6), Inches(0.35), Inches(12), Inches(0.3), kicker.upper(), size=11, color=TEAL,
         bold=True, name="Kicker")
    text(slide, Inches(0.6), Inches(0.65), Inches(12.1), Inches(1.0), title, size=28, color=NAVY, bold=True,
         name="Title")
    text(slide, Inches(0.6), Inches(7.05), Inches(9), Inches(0.25),
         "Brand H Power Tools, South-East Europe (HU, RO, RS, BG). Fictional data, portfolio project.",
         size=9, color=MUTED, name="Footer")
    text(slide, Inches(11.9), Inches(7.05), Inches(0.85), Inches(0.25), f"{page} / 5", size=9, color=MUTED,
         align=PP_ALIGN.RIGHT, name="Page")


def style_chart(chart, legend=False, value_fmt="#,##0", label_size=10):
    chart.font.name = FONT
    chart.font.size = Pt(label_size)
    chart.font.color.rgb = MUTED
    chart.has_legend = legend
    if legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
    va = chart.value_axis
    va.has_major_gridlines = True
    va.major_gridlines.format.line.color.rgb = LINE
    va.format.line.fill.background()
    va.tick_labels.number_format = value_fmt
    va.tick_labels.number_format_is_linked = False
    ca = chart.category_axis
    ca.format.line.color.rgb = LINE
    ca.has_major_gridlines = False


def eur_k(v: float) -> str:
    return f"€{v / 1000:,.0f}k"


def pct(v: float, signed=False) -> str:
    return f"{v * 100:+.0f}%" if signed else f"{v * 100:.0f}%"


# --------------------------------------------------------------------------
def build() -> Path:
    n = numbers()
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    blank = prs.slide_layouts[6]
    bc = n["by_cat"]

    # ---------------- 1. results ----------------
    s = prs.slides.add_slide(blank)
    header(s, "H2 2026 results · weeks 1 June to 29 November",
           f"€{n['revenue'] / 1e6:.2f}M revenue at {pct(n['gm'])} gross margin; batteries grow, "
           f"rotary hammers shrink", 1)
    kpis = [(f"€{n['revenue'] / 1e6:.2f}M", "revenue, 26 weeks"),
            (f"{n['units'] / 1000:.1f}k", "units sold"),
            (f"{n['gm'] * 100:.1f}%", "gross margin"),
            (pct(n["bf_wow"], True), "Black Friday week vs previous")]
    x0, y0, cw = Inches(0.6), Inches(1.75), Inches(2.95)
    for i, (big, small) in enumerate(kpis):
        x = x0 + i * (cw + Inches(0.17))
        rect(s, x, y0, cw, Inches(1.15), PALE, name=f"KPI card {i + 1}", shape=MSO_SHAPE.ROUNDED_RECTANGLE)
        text(s, x + Inches(0.25), y0 + Inches(0.12), cw - Inches(0.4), Inches(0.6), big, size=32, bold=True,
             color=NAVY if i < 3 else TEAL)
        text(s, x + Inches(0.25), y0 + Inches(0.75), cw - Inches(0.4), Inches(0.3), small, size=12, color=MUTED)

    cd = CategoryChartData()
    cd.categories = [d.strftime("%d %b") for d in n["weekly"].index]
    cd.add_series("Revenue, EUR", [round(v) for v in n["weekly"].values])
    gf = s.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, Inches(0.5), Inches(3.15), Inches(7.4), Inches(3.75), cd)
    gf.name = "Weekly revenue chart"
    ch = gf.chart
    style_chart(ch, label_size=9)
    ch.has_title = True
    ch.chart_title.text_frame.text = "Weekly revenue, EUR"
    tr = ch.chart_title.text_frame.paragraphs[0].runs[0].font
    tr.size, tr.bold, tr.color.rgb, tr.name = Pt(12), True, NAVY, FONT
    ser = ch.plots[0].series[0]
    ser.format.line.color.rgb = NAVY
    ser.format.line.width = Pt(2.25)
    ser.smooth = False
    ser.marker.size = 5
    ser.marker.format.fill.solid()
    ser.marker.format.fill.fore_color.rgb = NAVY
    ser.marker.format.line.color.rgb = NAVY
    ch.value_axis.minimum_scale = 0
    ch.category_axis.tick_labels.font.size = Pt(8)

    # right: category growth table-like bars
    order = bc.sort_values("revenue", ascending=False)
    order = order[order.index != L.NO_CATEGORY]
    text(s, Inches(8.25), Inches(3.2), Inches(2.3), Inches(0.3), "Category", size=12, bold=True, color=NAVY)
    text(s, Inches(9.9), Inches(3.05), Inches(1.55), Inches(0.45), "Revenue share", size=10, color=MUTED,
         align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.BOTTOM)
    text(s, Inches(11.45), Inches(3.05), Inches(1.3), Inches(0.45), "Units, Oct-Nov vs Jun-Jul", size=10,
         color=MUTED, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.BOTTOM)
    yy = Inches(3.75)
    for cat, row in order.iterrows():
        trend = row["units_trend"]
        col = TEAL if trend > 0.05 else (RED if trend < -0.15 else MUTED)
        text(s, Inches(8.25), yy, Inches(2.3), Inches(0.3), cat, size=12, color=INK)
        text(s, Inches(10.55), yy, Inches(0.9), Inches(0.3), pct(row["share"]), size=12, color=INK,
             align=PP_ALIGN.RIGHT)
        text(s, Inches(11.6), yy, Inches(1.15), Inches(0.3), pct(trend, True), size=12, bold=True, color=col,
             align=PP_ALIGN.RIGHT)
        yy += Inches(0.42)
    text(s, Inches(8.25), yy + Inches(0.05), Inches(4.5), Inches(0.55),
         f"Countries: RO {pct(n['by_country']['RO'])}, HU {pct(n['by_country']['HU'])}, "
         f"BG {pct(n['by_country']['BG'])}, RS {pct(n['by_country']['RS'])} of revenue. "
         f"August dip {pct(n['aug_drop'], True)} in week 10, recovery from September.",
         size=11, color=MUTED)
    s.notes_slide.notes_text_frame.text = (
        "Half-year view. Total is flat seasonally: Jun-Jul and Oct-Nov weeks are almost equal, with an August "
        "holiday dip and a Black Friday spike. Inside the mix, batteries and chargers grow fast while rotary "
        "hammers lose about a quarter of their volume. Source: Weekly_Report and Monthly_Report sheets.")

    # ---------------- 2. price position ----------------
    s = prs.slides.add_slide(blank)
    rh = n["pi_cat"]["Rotary Hammers"]
    header(s, "Price position vs Competitors A, B, C",
           f"Rotary hammers are {pct(rh - 1)} above market and losing volume; the rest sit within ±10%", 2)
    cats = [c for c in L.CATEGORIES]
    vals = [n["pi_cat"][c] - 1 for c in cats]
    cd = CategoryChartData()
    cd.categories = cats
    cd.add_series("Our price vs market", [round(v, 4) for v in vals])
    gf = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Inches(0.5), Inches(1.7), Inches(7.3), Inches(5.1), cd)
    gf.name = "Price index chart"
    ch = gf.chart
    style_chart(ch, value_fmt="+0%;-0%;0%", label_size=11)
    ch.category_axis.reverse_order = True
    ch.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW
    ch.category_axis.tick_labels.font.size = Pt(12)
    ch.category_axis.tick_labels.font.color.rgb = INK
    ch.value_axis.minimum_scale = -0.10
    ch.value_axis.maximum_scale = 0.25
    ch.value_axis.major_unit = 0.05
    ch.has_title = True
    ch.chart_title.text_frame.text = "Our price vs market, category average"
    tr = ch.chart_title.text_frame.paragraphs[0].runs[0].font
    tr.size, tr.bold, tr.color.rgb, tr.name = Pt(12), True, NAVY, FONT
    plot = ch.plots[0]
    plot.series[0].invert_if_negative = False
    plot.gap_width = 60
    plot.has_data_labels = True
    dl = plot.data_labels
    dl.number_format = "+0.0%;-0.0%"
    dl.number_format_is_linked = False
    dl.position = XL_LABEL_POSITION.OUTSIDE_END
    dl.font.size = Pt(12)
    dl.font.bold = True
    dl.font.color.rgb = INK
    for i, v in enumerate(vals):
        pt = plot.series[0].points[i]
        pt.format.fill.solid()
        pt.format.fill.fore_color.rgb = RED if v > 0.10 else (TEAL if v < 0 else NAVY)
    for dpt in plot.series[0]._element.xpath("c:dPt"):     # a point inverts a negative bar unless told not to
        inv = dpt.makeelement(qn("c:invertIfNegative"), {"val": "0"})
        dpt.find(qn("c:idx")).addnext(inv)

    x = Inches(8.25)
    rh_units = bc.loc["Rotary Hammers", "units_trend"]
    n_rh_above = int(n["above_by_cat"].get("Rotary Hammers", 0))
    n_rh = int(n["n_cat_compared"].get("Rotary Hammers", 0))
    callouts = [
        (f"{n_rh_above} of {n_rh}", "rotary hammers priced more than 10% above the competitor average", RED),
        (pct(rh_units, True), "rotary hammer units, Oct-Nov vs Jun-Jul (portfolio total: flat)", RED),
        (f"{n['n_above']} of {n['n_compared']}", "SKUs in the index are above market by more than 10%", NAVY),
    ]
    yy = Inches(1.8)
    for big, small, col in callouts:
        text(s, x, yy, Inches(4.5), Inches(0.6), big, size=30, bold=True, color=col)
        text(s, x, yy + Inches(0.62), Inches(4.5), Inches(0.5), small, size=13, color=INK)
        yy += Inches(1.35)
    rect(s, x, Inches(5.95), Inches(4.5), Inches(0.9), PALE, name="Method note", shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    text(s, x + Inches(0.15), Inches(6.02), Inches(4.2), Inches(0.8),
         "Index = our list price / average competitor price. Category = average of SKU indexes. "
         "5 SKUs with a data-error list price are excluded.", size=10, color=MUTED)
    s.notes_slide.notes_text_frame.text = (
        "Why the average and not the minimum competitor price: the minimum is one data point, often a promotion "
        "or a budget brand, and it makes every product look expensive. The average is the market level the "
        "customer sees across the shelf. Source: Price_Index sheet.")

    # ---------------- 3. data issues ----------------
    s = prs.slides.add_slide(blank)
    total_issues = sum(len(v) for v in n["dq"].values())
    header(s, "Product master data quality",
           f"{total_issues} product master records need fixing before the next price list", 3)
    w = n["worst_outlier"]
    cards = [
        (len(n["dq"]["Empty EAN"]), "Empty EAN",
         "Products cannot be listed by retailers or scanned at the till.",
         "Fill from supplier data; make EAN mandatory with a check-digit rule."),
        (len(n["dq"]["Duplicate SKU"]), "Duplicate SKU",
         "Old listings kept under the same code, with older prices. Lookups take whichever comes first.",
         "Merge into one record; SKU becomes a unique key."),
        (len(n["dq"]["Price outlier"]), "Price outliers",
         f"List price 10x too high, e.g. {w['sku']}: €{w['list_price_eur']:,.2f} vs category median "
         f"€{n['worst_median']:,.2f}.",
         "Correct the typo; changes over 3x the category median need approval."),
        (len(n["dq"]["Missing category"]), "Missing category",
         f"{eur_k(n['nocat_rev'])} of revenue sits outside every category report, including the "
         f"#{n['best_nocat_rank']} best-selling SKU.",
         "Assign category; block saving a product without one."),
    ]
    cw, gap = Inches(2.88), Inches(0.2)
    for i, (num, name, impact, fix) in enumerate(cards):
        x = Inches(0.6) + i * (cw + gap)
        rect(s, x, Inches(1.8), cw, Inches(4.95), PALE, name=f"Issue card {i + 1}", shape=MSO_SHAPE.ROUNDED_RECTANGLE)
        text(s, x + Inches(0.25), Inches(1.95), cw - Inches(0.5), Inches(0.9), str(num), size=48, bold=True,
             color=RED)
        text(s, x + Inches(0.25), Inches(2.9), cw - Inches(0.5), Inches(0.4), name, size=16, bold=True, color=NAVY)
        text(s, x + Inches(0.25), Inches(3.4), cw - Inches(0.5), Inches(1.6), impact, size=13, color=INK)
        text(s, x + Inches(0.25), Inches(5.05), cw - Inches(0.5), Inches(0.3), "FIX", size=10, bold=True,
             color=TEAL)
        text(s, x + Inches(0.25), Inches(5.35), cw - Inches(0.5), Inches(1.3), fix, size=13, color=INK)
    s.notes_slide.notes_text_frame.text = (
        "All four checks are formulas on the DQ_Checks sheet (COUNTBLANK, ROWS minus unique count, median-based "
        "outlier rule, COUNTBLANK) with the list of SKUs next to each count. The counts match the defects planted "
        "by the generator: 7, 4, 5, 3. In a real database I would fix the records with the data owner and add the "
        "rules at the point of entry so the errors do not come back.")

    # ---------------- 4. recommendations ----------------
    s = prs.slides.add_slide(blank)
    bt = bc.loc["Batteries & Chargers"]
    header(s, "Recommendations", "Three moves: reprice rotary hammers, push battery kits, lock master data", 4)
    recs = [
        ("Bring rotary hammers to within +10% of market",
         [f"Index {rh:.2f}: {pct(rh - 1)} above the competitor average.",
          f"Units {pct(rh_units, True)} while the portfolio is flat.",
          "Test a price cut on the top 3 SKUs in one country first."],
         "Goal: stop the volume decline at margin ≥ 35%"),
        ("Grow batteries & chargers through kits",
         [f"Best margin in the portfolio: {pct(bt['gm'])}.",
          f"Units {pct(bt['units_trend'], True)}, Oct-Nov vs Jun-Jul.",
          "Bundle a battery kit with drill drivers, the #1 category."],
         f"Goal: lift category share from {pct(bt['share'])} to 25%"),
        ("Make the product master trustworthy",
         [f"Fix the {total_issues} records found on DQ_Checks.",
          "Add entry rules: unique SKU, EAN, category, price check.",
          "Run the checks every week with the report macro."],
         "Goal: 0 open data issues by end of January"),
    ]
    cw, gap = Inches(3.9), Inches(0.25)
    for i, (title, bullets, goal) in enumerate(recs):
        x = Inches(0.6) + i * (cw + gap)
        rect(s, x, Inches(1.8), cw, Inches(4.95), PALE, name=f"Recommendation {i + 1}",
             shape=MSO_SHAPE.ROUNDED_RECTANGLE)
        circle_num(s, x + Inches(0.3), Inches(2.05), i + 1, fill=[RED, TEAL, NAVY][i])
        text(s, x + Inches(0.3), Inches(2.75), cw - Inches(0.6), Inches(0.9), title, size=18, bold=True,
             color=NAVY)
        box = text(s, x + Inches(0.3), Inches(3.75), cw - Inches(0.6), Inches(2.0),
                   [[f"– {b}"] for b in bullets], size=14, color=INK, spacing_after=8)
        box.name = f"Recommendation {i + 1} points"
        text(s, x + Inches(0.3), Inches(5.95), cw - Inches(0.6), Inches(0.6), goal, size=13, bold=True,
             color=[RED, TEAL, NAVY][i])
    s.notes_slide.notes_text_frame.text = (
        "Each recommendation comes from one of the three analyses: price index, sales and margin mix, data "
        "quality. The goals are proposals to agree with the team, not commitments.")

    # ---------------- 5. next steps ----------------
    s = prs.slides.add_slide(blank)
    header(s, "Next steps", "Next steps: clean the data first, then test the price change", 5)
    steps = [
        ("Week 51", "Clean the master data",
         f"Correct the {total_issues} records with the data owner; rerun DQ_Checks until every check shows OK."),
        ("Week 2", "Price test, rotary hammers",
         "Lower the 3 best-selling rotary hammers by 8% in RS (smallest market); keep HU, RO, BG as control."),
        ("Week 2-6", "Battery kit offer",
         "Drill driver + 2×4.0Ah kit in RO and HU; track attach rate in the weekly report."),
        ("Every Monday", "Weekly report",
         "Paste new rows, run RefreshAndExport, send the PDF; check.py confirms the numbers."),
        ("Q1", "Dashboard",
         "Power BI on the same three tables (Windows needed); monthly competitor price checks."),
    ]
    n_steps = len(steps)
    left, right = Inches(0.6), Inches(12.73)
    step_w = (right - left) // n_steps
    line_y = Inches(2.55)
    conn = s.shapes.add_connector(1, left + Inches(0.25), line_y, right - Inches(0.25), line_y)
    conn.line.color.rgb = LINE
    conn.line.width = Pt(2)
    conn.name = "Timeline"
    for i, (when, what, detail) in enumerate(steps):
        x = left + i * step_w
        text(s, x, Inches(1.75), step_w - Inches(0.2), Inches(0.35), when, size=13, bold=True, color=TEAL)
        circle_num(s, x, line_y - Inches(0.25), i + 1, fill=NAVY)
        text(s, x, Inches(3.15), step_w - Inches(0.25), Inches(0.75), what, size=16, bold=True, color=NAVY)
        text(s, x, Inches(3.95), step_w - Inches(0.3), Inches(2.4), detail, size=13, color=INK)
    rect(s, Inches(0.6), Inches(6.2), Inches(12.13), Inches(0.62), PALE, name="Decision box",
         shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    text(s, Inches(0.85), Inches(6.2), Inches(11.7), Inches(0.62),
         [("Decision needed today: ", {"bold": True, "color": NAVY}),
          ("approve the RS price test for rotary hammers and name the master data owner.", {})],
         size=14, color=INK, anchor=MSO_ANCHOR.MIDDLE)
    s.notes_slide.notes_text_frame.text = (
        "Order matters: the price test needs correct list prices, so the data clean-up comes first. "
        "Week numbers refer to December 2026 and January 2027.")

    OUT.parent.mkdir(exist_ok=True)
    prs.core_properties.title = "Brand H Power Tools portfolio review H2 2026"
    prs.core_properties.author = "Product Portfolio Intern (portfolio project)"
    prs.save(OUT)
    return OUT


if __name__ == "__main__":
    print(f"written {build()}")
