"""
Generate a JLL-style 'Hudson Yards Office Perspectives' slide using python-pptx.

Data is loaded from the ./data/ folder:
  - data/vacancy_trends.csv          : quarterly Direct/Sublet/Overall series
  - data/large_block_availabilities.csv : right-side data table (10 rows)
  - data/summary_stats.json          : Q4 totals + end-of-line label values

Outputs: hudson_yards.pptx in the same folder.
"""

import csv
import json
import pathlib

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from lxml import etree


# ---------- Data loaders (stdlib only) ----------
DATA_DIR = pathlib.Path(__file__).parent / "data"


def load_trends():
    """Return (quarters, direct, sublet, overall) as parallel lists of float.

    CSV stores percentages as numbers (e.g. ``1.5`` means 1.5%). The chart's
    value axis uses the Excel ``0%`` format, which multiplies by 100 and
    appends ``%``, so it expects decimal fractions. Convert here so 1.5 -> 0.015.
    """
    quarters, direct, sublet, overall = [], [], [], []
    with open(DATA_DIR / "vacancy_trends.csv", newline="") as f:
        for row in csv.DictReader(f):
            quarters.append(row["quarter"])
            direct.append(float(row["direct"]) / 100.0)
            sublet.append(float(row["sublet"]) / 100.0)
            overall.append(float(row["overall"]) / 100.0)
    if len(quarters) != 29:
        raise ValueError(
            f"vacancy_trends.csv: expected 29 rows, got {len(quarters)}"
        )
    return quarters, direct, sublet, overall


def load_availabilities():
    """Return list of dicts; multi-line cells use literal '\\n' in CSV."""
    rows = []
    with open(DATA_DIR / "large_block_availabilities.csv", newline="") as f:
        for row in csv.DictReader(f):
            row["total_contiguous_sf"] = int(row["total_contiguous_sf"])
            # Unescape literal \n in CSV cells into real newlines
            row["space_information"] = row["space_information"].replace("\\n", "\n")
            rows.append(row)
    return rows


def load_stats():
    with open(DATA_DIR / "summary_stats.json") as f:
        return json.load(f)


trends_quarters, direct, sublet, overall = load_trends()
availabilities = load_availabilities()
stats = load_stats()

# ---------- Palette (approximated from the JLL slide) ----------
COLOR_HEADER_RED   = RGBColor(0xB1, 0x1B, 0x1B)   # small "Hudson Yards Office Perspectives" label
COLOR_TITLE        = RGBColor(0x2F, 0x2F, 0x2F)
COLOR_SUBTITLE     = RGBColor(0x4A, 0x4A, 0x4A)
COLOR_PINK         = RGBColor(0xD8, 0x8A, 0xB6)   # Direct
COLOR_TEAL         = RGBColor(0x2E, 0x86, 0xAB)   # Sublet
COLOR_BLACK        = RGBColor(0x1F, 0x1F, 0x1F)   # Overall (dashed)
COLOR_TABLE_HEADER = RGBColor(0x2C, 0x55, 0x6E)
COLOR_TABLE_ALT    = RGBColor(0xF2, 0xF2, 0xF2)
COLOR_LIGHT_GRID   = RGBColor(0xD9, 0xD9, 0xD9)
COLOR_SUMMARY_DIR  = RGBColor(0xE9, 0xCE, 0xDE)
COLOR_SUMMARY_SUB  = RGBColor(0xBE, 0xD9, 0xE7)
COLOR_SUMMARY_OV   = RGBColor(0x2A, 0x2A, 0x2A)

# ---------- Build presentation (16:9 widescreen) ----------
prs = Presentation()
prs.slide_width  = Inches(13.333)
prs.slide_height = Inches(7.5)
slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank


def add_textbox(left, top, width, height, text, *,
                font_size=12, bold=False, italic=False,
                color=COLOR_TITLE, align=PP_ALIGN.LEFT, font_name="Calibri"):
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.margin_left = tf.margin_right = Emu(0)
    tf.margin_top = tf.margin_bottom = Emu(0)
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.name = font_name
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return tb


# ---------- Header label ----------
add_textbox(Inches(0.5), Inches(0.25), Inches(6), Inches(0.3),
            "Hudson Yards Office Perspectives",
            font_size=12, color=COLOR_HEADER_RED)

# ---------- Title + subtitle ----------
add_textbox(Inches(0.5), Inches(0.55), Inches(12.3), Inches(0.7),
            "Trophy vacancy declines further given the lack of newly built space",
            font_size=28, color=COLOR_TITLE)

add_textbox(Inches(0.5), Inches(1.15), Inches(12.3), Inches(0.4),
            "Existing large blocks are heavily concentrated in older, renovated properties on the periphery of the submarket.",
            font_size=14, italic=True, color=COLOR_SUBTITLE)

# ============================================================
# LEFT: summary strip + line chart
# ============================================================
chart_left   = Inches(0.5)
chart_top    = Inches(2.85)   # leave clearance for the summary strip above
chart_width  = Inches(6.6)
chart_height = Inches(4.15)

# --- Summary strip: "Total <as_of_quarter> Trophy vacancy by lease type (s.f.)"
add_textbox(chart_left, Inches(1.85), chart_width, Inches(0.3),
            f"Total {stats['as_of_quarter']} Trophy vacancy by lease type (s.f.)",
            font_size=10, bold=True, color=COLOR_TITLE)

# 1-row, 3-col summary table
sum_tbl_top = Inches(2.10)
sum_tbl_h   = Inches(0.35)
sum_tbl = slide.shapes.add_table(2, 3, chart_left, sum_tbl_top,
                                 chart_width, Inches(0.62)).table
# Set column widths roughly equal
col_w = int(chart_width / 3)
for i in range(3):
    sum_tbl.columns[i].width = col_w
# Pin row heights so the value row doesn't overflow into the chart
sum_tbl.rows[0].height = Inches(0.28)
sum_tbl.rows[1].height = Inches(0.34)

# Header row
hdr_data = [("Direct", COLOR_SUMMARY_DIR, COLOR_TITLE),
            ("Sublet", COLOR_SUMMARY_SUB, COLOR_TITLE),
            ("Overall", COLOR_SUMMARY_OV, RGBColor(0xFF, 0xFF, 0xFF))]
for i, (label, fill, fg) in enumerate(hdr_data):
    cell = sum_tbl.cell(0, i)
    cell.fill.solid()
    cell.fill.fore_color.rgb = fill
    cell.text = label
    for p in cell.text_frame.paragraphs:
        p.alignment = PP_ALIGN.CENTER
        for r in p.runs:
            r.font.bold = True
            r.font.size = Pt(11)
            r.font.color.rgb = fg

val_data = [
    f"{stats['totals_sf']['direct']:,}",
    f"{stats['totals_sf']['sublet']:,}",
    f"{stats['totals_sf']['overall']:,}",
]
for i, v in enumerate(val_data):
    cell = sum_tbl.cell(1, i)
    cell.fill.solid()
    cell.fill.fore_color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    cell.text = v
    for p in cell.text_frame.paragraphs:
        p.alignment = PP_ALIGN.CENTER
        for r in p.runs:
            r.font.bold = True
            r.font.size = Pt(12)
            r.font.color.rgb = COLOR_TITLE

# --- Line chart ---
# Quarterly categories and series come from data/vacancy_trends.csv
# Series order is fixed: Direct, Sublet, Overall (matches chart styling + labels)
quarters = trends_quarters

chart_data = CategoryChartData()
chart_data.categories = quarters
chart_data.add_series("Direct",  direct)
chart_data.add_series("Sublet",  sublet)
chart_data.add_series("Overall", overall)

graphic_frame = slide.shapes.add_chart(
    XL_CHART_TYPE.LINE, chart_left, chart_top, chart_width, chart_height, chart_data
)
chart = graphic_frame.chart
chart.has_title = False
chart.has_legend = True
chart.legend.position = XL_LEGEND_POSITION.BOTTOM
chart.legend.include_in_layout = False
for p in chart.legend.font._element.getparent().iter():
    pass
chart.legend.font.size = Pt(10)

# Style each series
series_styles = [
    (COLOR_PINK,  False, False),   # Direct
    (COLOR_TEAL,  False, False),   # Sublet
    (COLOR_BLACK, True,  True),    # Overall - dashed
]
for series, (color, dashed, is_overall) in zip(chart.series, series_styles):
    line = series.format.line
    line.color.rgb = color
    line.width = Pt(2.25)
    if dashed:
        # set dash style via XML
        ln = line._get_or_add_ln()
        prstDash = etree.SubElement(ln, qn('a:prstDash'))
        prstDash.set('val', 'dash')

    # Remove markers
    ser_xml = series._element
    marker = ser_xml.find(qn('c:marker'))
    if marker is None:
        marker = etree.SubElement(ser_xml, qn('c:marker'))
    sym = marker.find(qn('c:symbol'))
    if sym is None:
        sym = etree.SubElement(marker, qn('c:symbol'))
    sym.set('val', 'none')

# Add data label on last point only for each series
# Pulled from summary_stats.json so chart callouts and summary table stay in sync.
_pct = stats["end_of_line_pct"]
end_labels = {
    0: f"{_pct['direct']:.1f}%",
    1: f"{_pct['sublet']:.1f}%",
    2: f"{_pct['overall']:.1f}%",
}

# Per OOXML CT_LineSer schema, <c:dLbls> must precede <c:cat>/<c:val>/<c:smooth>.
# Appending it to the end of <c:ser> silently breaks line rendering in Keynote
# and mac PowerPoint.
_LINE_SER_TAIL = {'dPt', 'trendline', 'errBars', 'cat', 'val', 'smooth', 'extLst'}
def _insert_in_ser(ser_el, new_el):
    for i, child in enumerate(ser_el):
        if etree.QName(child).localname in _LINE_SER_TAIL:
            ser_el.insert(i, new_el)
            return
    ser_el.append(new_el)

for idx, series in enumerate(chart.series):
    ser_xml = series._element
    # Remove any existing dLbls
    for old in ser_xml.findall(qn('c:dLbls')):
        ser_xml.remove(old)

    dLbls = etree.Element(qn('c:dLbls'))
    _insert_in_ser(ser_xml, dLbls)
    dLbl = etree.SubElement(dLbls, qn('c:dLbl'))
    idx_el = etree.SubElement(dLbl, qn('c:idx'))
    idx_el.set('val', str(len(quarters) - 1))
    tx = etree.SubElement(dLbl, qn('c:tx'))
    rich = etree.SubElement(tx, qn('c:rich'))
    bodyPr = etree.SubElement(rich, qn('a:bodyPr'))
    bodyPr.set('wrap', 'square')
    etree.SubElement(rich, qn('a:lstStyle'))
    p_el = etree.SubElement(rich, qn('a:p'))
    pPr = etree.SubElement(p_el, qn('a:pPr'))
    defRPr = etree.SubElement(pPr, qn('a:defRPr'))
    defRPr.set('sz', '1100')
    defRPr.set('b', '1')
    fill = etree.SubElement(defRPr, qn('a:solidFill'))
    clr = etree.SubElement(fill, qn('a:srgbClr'))
    color = series_styles[idx][0]
    clr.set('val', '{:02X}{:02X}{:02X}'.format(color[0], color[1], color[2]))
    r_el = etree.SubElement(p_el, qn('a:r'))
    rPr = etree.SubElement(r_el, qn('a:rPr'))
    rPr.set('lang', 'en-US')
    rPr.set('sz', '1100')
    rPr.set('b', '1')
    fill2 = etree.SubElement(rPr, qn('a:solidFill'))
    clr2 = etree.SubElement(fill2, qn('a:srgbClr'))
    clr2.set('val', '{:02X}{:02X}{:02X}'.format(color[0], color[1], color[2]))
    t_el = etree.SubElement(r_el, qn('a:t'))
    t_el.text = end_labels[idx]
    # Per CT_DLbl schema, show flags belong inside <c:dLbl> AFTER <c:tx>; they
    # tell the renderer "ignore the series-default fields, use my custom <c:tx>".
    for tag in ('c:showLegendKey', 'c:showVal', 'c:showCatName',
                'c:showSerName', 'c:showPercent', 'c:showBubbleSize'):
        el = etree.SubElement(dLbl, qn(tag))
        el.set('val', '0')

    # Per CT_DLbls schema, sibling show flags AFTER the dLbl children control
    # the SERIES-WIDE default. Without them, every OTHER data point falls back
    # to PowerPoint's built-in default (show series name + category + value),
    # which produces a wall of overlapping labels across the chart.
    for tag in ('c:showLegendKey', 'c:showVal', 'c:showCatName',
                'c:showSerName', 'c:showPercent', 'c:showBubbleSize'):
        el = etree.SubElement(dLbls, qn(tag))
        el.set('val', '0')

# Axis styling
value_axis = chart.value_axis
value_axis.maximum_scale = 0.20
value_axis.minimum_scale = 0.0
value_axis.major_unit = 0.02
value_axis.tick_labels.number_format = '0%'
value_axis.tick_labels.font.size = Pt(9)

cat_axis = chart.category_axis
cat_axis.tick_labels.font.size = Pt(8)

# Y-axis title (vacancy rate)
add_textbox(Inches(0.05), Inches(4.5), Inches(0.5), Inches(0.3),
            "Trophy vacancy rates",
            font_size=8, color=COLOR_SUBTITLE)

# ============================================================
# RIGHT: Hudson Yards Large Block Availabilities table
# ============================================================
table_left  = Inches(7.4)
table_top   = Inches(1.85)
table_width = Inches(5.5)

# Title bar above table
title_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                                   table_left, table_top,
                                   table_width, Inches(0.4))
title_bar.line.fill.background()
title_bar.fill.solid()
title_bar.fill.fore_color.rgb = COLOR_TABLE_HEADER
tf = title_bar.text_frame
tf.margin_left = tf.margin_right = Inches(0.1)
tf.margin_top = tf.margin_bottom = Emu(0)
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "Hudson Yards Large Block Availabilities"
r.font.size = Pt(13)
r.font.bold = True
r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

# Data table — header row is presentation copy, body rows come from CSV
rows_data = [
    ["Address", "Property class", "Space type",
     "Total contiguous\nspace available (s.f.)", "Space information"],
]
for a in availabilities:
    rows_data.append([
        a["address"],
        a["property_class"],
        a["space_type"],
        f"{a['total_contiguous_sf']:,}",
        a["space_information"],
    ])
n_rows = len(rows_data)
n_cols = 5

tbl_shape = slide.shapes.add_table(n_rows, n_cols, table_left, table_top + Inches(0.4),
                                   table_width, Inches(4.7))
tbl = tbl_shape.table

# Column widths (proportional)
col_widths = [1.5, 0.9, 0.8, 1.2, 1.1]
total = sum(col_widths)
for i, w in enumerate(col_widths):
    tbl.columns[i].width = Inches(w / total * 5.5)

# Header row
for c in range(n_cols):
    cell = tbl.cell(0, c)
    cell.fill.solid()
    cell.fill.fore_color.rgb = COLOR_TABLE_HEADER
    cell.text = ""
    tf = cell.text_frame
    tf.margin_left = tf.margin_right = Inches(0.05)
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    p.text = rows_data[0][c]
    for run in p.runs:
        run.font.bold = True
        run.font.size = Pt(10)
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

# Body rows
for r_idx in range(1, n_rows):
    for c_idx in range(n_cols):
        cell = tbl.cell(r_idx, c_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = (COLOR_TABLE_ALT
                                    if r_idx % 2 == 0
                                    else RGBColor(0xFF, 0xFF, 0xFF))
        cell.text = ""
        tf = cell.text_frame
        tf.margin_left = tf.margin_right = Inches(0.05)
        tf.margin_top = tf.margin_bottom = Inches(0.02)
        tf.word_wrap = True

        text = rows_data[r_idx][c_idx]
        lines = text.split("\n")
        for li, line in enumerate(lines):
            p = tf.paragraphs[0] if li == 0 else tf.add_paragraph()
            p.alignment = PP_ALIGN.CENTER if c_idx != 0 else PP_ALIGN.LEFT
            run = p.add_run()
            run.text = line
            run.font.size = Pt(9.5)
            run.font.color.rgb = COLOR_TITLE

# Row heights — keep header row a bit taller
tbl.rows[0].height = Inches(0.5)
for r_idx in range(1, n_rows):
    tbl.rows[r_idx].height = Inches(0.38)

# ---------- Footer ----------
add_textbox(Inches(0.5), Inches(7.05), Inches(4), Inches(0.3),
            "Source: JLL Research",
            font_size=9, color=COLOR_SUBTITLE)
add_textbox(Inches(0.5), Inches(7.25), Inches(1), Inches(0.25),
            "9",
            font_size=9, color=COLOR_SUBTITLE)
add_textbox(Inches(8.5), Inches(7.25), Inches(4.5), Inches(0.25),
            "© JONES LANG LASALLE IP, INC. 2026",
            font_size=9, color=COLOR_SUBTITLE, align=PP_ALIGN.RIGHT)

out = "hudson_yards_v2.pptx"
prs.save(out)
print(f"Wrote {out}")
