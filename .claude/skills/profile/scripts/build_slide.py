#!/usr/bin/env python3
"""
PowerPoint Profile Slide — Reference Implementation
=====================================================
IB-style 1-pager matching the screenshot layout.
Claude reads this script and adapts it with actual company data.

Dependencies: pip install python-pptx matplotlib Pillow
"""

import sys
from io import BytesIO
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from lxml import etree
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker

# ══════════════════════════════════════════════════════════════════
# BNP PARIBAS COLOR PALETTE (RGB tuples)
# ══════════════════════════════════════════════════════════════════
GREEN_DARK  = RGBColor(0x00, 0x58, 0x3D)
GREEN_MID   = RGBColor(0x00, 0x91, 0x5A)
GREEN_ACC   = RGBColor(0x40, 0x91, 0x6C)
GREEN_LIGHT = RGBColor(0xB7, 0xE4, 0xC7)
GREEN_BG    = RGBColor(0xE8, 0xF5, 0xE9)
WHITE       = RGBColor(0xFF, 0xFF, 0xFF)
BLACK       = RGBColor(0x1A, 0x1A, 0x1A)
GRAY        = RGBColor(0x66, 0x66, 0x66)
LIGHT_GRAY  = RGBColor(0xBB, 0xBB, 0xBB)

# Matplotlib hex colors
MPL_COLORS = ['#00583D', '#00915A', '#40916C', '#52B788', '#B7E4C7', '#D8F3DC']

# ══════════════════════════════════════════════════════════════════
# SLIDE DIMENSIONS (Widescreen 16:9)
# ══════════════════════════════════════════════════════════════════
SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

# Layout zones (inches)
MARGIN     = 0.25
HEADER_H   = 0.55
FOOTER_H   = 0.35
NOTES_H    = 0.2

CONTENT_T  = 0.7     # top of main content
ZOOM_T     = 4.45    # top of zoom panels
ZOOM_B     = 6.85    # bottom of zoom panels
NOTES_T    = ZOOM_B + 0.05
FOOTER_T   = SLIDE_H.inches - FOOTER_H

# Column positions
LEFT_X     = MARGIN
LEFT_W     = 1.85
CENTER_X   = LEFT_X + LEFT_W + 0.15
CENTER_W   = 3.95
RIGHT_X    = CENTER_X + CENTER_W + 0.15
RIGHT_W    = SLIDE_W.inches - RIGHT_X - MARGIN

# Zoom positions
ZOOM1_X    = MARGIN
ZOOM1_W    = (SLIDE_W.inches - 2 * MARGIN - 0.2) / 2
ZOOM2_X    = ZOOM1_X + ZOOM1_W + 0.2
ZOOM2_W    = ZOOM1_W
ZOOM_H     = ZOOM_B - ZOOM_T

# ══════════════════════════════════════════════════════════════════
# COMPANY DATA — Claude replaces this entire section
# ══════════════════════════════════════════════════════════════════
COMPANY_NAME      = "Sample Bank SA"
COMPANY_SHORT     = "Sample Bank"
LOGO_TEXT         = "SAMPLE BANK"   # fallback if no logo image
PROFILE_DATE      = "April 2026"
FOOTER_TEXT       = "Company profile"

MANAGEMENT = [
    ("John Smith", "CEO"),
    ("Jane Doe", "CFO"),
    ("Robert Brown", "Chairman of the Board"),
]

KEY_METRICS = [
    ("€24bn", "Total assets"),
    ("€327m", "Net result"),
    ("28.7%", "CET1 ratio"),
    ("370", "Branches"),
    ("~1.7m", "Clients"),
]

OVERVIEW_BULLETS = [
    ("Founded in 1956", "by the Van Rompuy family, Sample Bank is a mid-sized Belgian retail bank-insurer serving over 1.7m customers in Belgium and the Netherlands"),
    ("Offers a family-focused product suite", "— savings, mortgage lending, insurance and wealth management — through its banking and insurance arms"),
    ("Operates a hybrid distribution model:", "370 branch offices, an advanced digital channel, and an extensive network of self-employed tied agents"),
    ("Strong commercial momentum", "driven by an efficient operating model, delivering robust profitability and a high solvency ratio"),
    ("Historically organic growth", "with a measured expansion of the Dutch franchise (Argenta Nederland) and a growing share of the Belgian deposits market"),
]

# ── Slide 2 mini-bandeau data (last FY only) ─────────────────────
BANDEAU_HQ = "Antwerp, Belgium"
BANDEAU_FOUNDED = "Founded 1956"
BANDEAU_EMPLOYEES = "~3,900 employees"
BANDEAU_REGULATOR = "Regulator: NBB / ECB"
BANDEAU_STAKEHOLDER_NAME = "Peter Devlies"
BANDEAU_STAKEHOLDER_TITLE = "CEO (since Jan 2023)"
BANDEAU_STAKEHOLDER2_NAME = "Christian Van Rompuy"
BANDEAU_STAKEHOLDER2_TITLE = "Chair of the Board"
BANDEAU_STRUCTURE_BULLETS = [
    "Parent holding: Argenta Bank- en Verzekeringsgroep (BVg)",
    "Two operating pillars — banking (Argenta Spaarbank) and insurance (Argenta Assuranties)",
    "Dutch franchise via Argenta Nederland; AM arm via Argenta Asset Management (LUX)",
]
# Six last-FY KPI boxes: (big_figure, small_caption)
BANDEAU_KPIS = [
    ("€918m",   "FY24 Net banking income"),
    ("€327m",   "FY24 Net profit"),
    ("€44.0bn", "FY24 Loans to customers"),
    ("20.4%",   "FY24 RoNE"),
    ("28.7%",   "FY24 CET1 ratio"),
    ("€43.7bn", "FY24 Customer deposits"),
]

# Financial table data: (metric, [y1, y2, y3, y4, cagr_str], section, is_bold)
FIN_TABLE_HEADER = ["In €m — FYE 31/12", "2021a", "2022a", "2023a", "2024a", "'21-'24\nCAGR"]
FIN_TABLE_ROWS = [
    # (metric, values_as_strings, section_label_or_None, is_bold)
    ("Income statement", [], "section", False),
    ("Net operating income",  ["805", "814", "928", "918", "4.5%"], None, False),
    ("Operating expenses",    ["(418)", "(454)", "(456)", "(442)", "1.9%"], None, False),
    ("Cost of risk",          ["(1.4)", "0.0", "(0.1)", "(0.5)", "(27.2)%"], None, False),
    ("Profit before tax",     ["364", "307", "430", "453", "7.5%"], None, False),
    ("Net profit",            ["268", "238", "310", "327", "6.8%"], None, True),
    ("Balance sheet", [], "section", False),
    ("Loans to customers",    ["37,954", "40,664", "42,013", "44,049", "5.1%"], None, False),
    ("Deposits",              ["39,979", "41,815", "42,421", "43,679", "3.0%"], None, False),
    ("TBV",                   ["3,159", "3,101", "3,537", "3,780", "6.2%"], None, False),
    ("RWA",                   ["11,579", "11,689", "12,766", "10,700", "(2.6)%"], None, False),
    ("KPIs", [], "section", False),
    ("Fee income",            ["33.2%", "33.2%", "29.8%", "35.9%", ""], None, False),
    ("Cost-to-income",        ["44.1%", "46.9%", "42.0%", "41.6%", ""], None, False),
    ("RoNE",                  ["16.7%", "14.1%", "17.0%", "20.4%", ""], None, False),
    ("CET1 ratio",            ["21.6%", "22.0%", "22.4%", "28.7%", ""], None, False),
]

SHAREHOLDERS = [
    ("Van Rompuy family", 87, MPL_COLORS[0]),
    ("Argen-Co cv", 13, MPL_COLORS[2]),
]

# Zoom 1 data — example: AuM evolution bar chart
ZOOM1_TITLE = "Loans & Deposits breakdown"
ZOOM1_TYPE  = "dual_pie"  # "bar", "pie", "dual_pie", "timeline", "org_chart"

# Zoom 2 data — example: Group structure
ZOOM2_TITLE = "Group structure"
ZOOM2_TYPE  = "org_chart"

NOTES_TEXT = "Notes: (1) As of FY24. (2) As of FY25. Sources: Company information, annual reports."

OUTPUT_PATH = sys.argv[1] if len(sys.argv) > 1 else "profiles/sample-bank/sample-bank-profile.pptx"

# ══════════════════════════════════════════════════════════════════
# HELPERS
# ══════════════════════════════════════════════════════════════════
def add_rect(slide, left, top, width, height, fill_color):
    """Add a filled rectangle shape."""
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    shape.line.fill.background()  # no border
    return shape

def add_textbox(slide, left, top, width, height, text="", font_size=9,
                bold=False, italic=False, color=BLACK, align=PP_ALIGN.LEFT,
                font_name="Calibri"):
    """Add a text box with formatted text."""
    txBox = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = txBox.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.bold = bold
    p.font.italic = italic
    p.font.color.rgb = color
    p.font.name = font_name
    p.alignment = align
    return txBox

def add_section_title(slide, left, top, width, text):
    """Add an italic green section title."""
    return add_textbox(slide, left, top, width, 0.2, text,
                       font_size=9, bold=True, italic=True, color=GREEN_DARK)

def make_pie_chart(labels, sizes, colors, figsize=(1.8, 1.8)):
    """Generate a pie chart image and return as BytesIO."""
    fig, ax = plt.subplots(figsize=figsize)
    wedges, texts, autotexts = ax.pie(
        sizes, labels=None, colors=colors, autopct='%1.0f%%',
        startangle=90, textprops={'fontsize': 7, 'fontfamily': 'sans-serif'}
    )
    for t in autotexts:
        t.set_color('white')
        t.set_fontweight('bold')
    ax.legend(labels, loc='center left', bbox_to_anchor=(1, 0.5),
              fontsize=6, frameon=False)
    plt.tight_layout()
    buf = BytesIO()
    fig.savefig(buf, format='png', dpi=200, bbox_inches='tight',
                transparent=True, pad_inches=0.05)
    buf.seek(0)
    plt.close(fig)
    return buf

def make_bar_chart(labels, values, title="", ylabel="", figsize=(4.5, 2.2), cagr_text=None):
    """Generate a bar chart image and return as BytesIO."""
    fig, ax = plt.subplots(figsize=figsize)
    bars = ax.bar(labels, values, color=MPL_COLORS[0], width=0.6, edgecolor='none')

    # Value labels on top of bars
    for bar, val in zip(bars, values):
        ax.text(bar.get_x() + bar.get_width()/2, bar.get_height() + max(values)*0.02,
                f'{val:,.0f}', ha='center', va='bottom', fontsize=7, fontweight='bold',
                fontfamily='sans-serif')

    ax.set_ylabel(ylabel, fontsize=7, fontfamily='sans-serif')
    ax.tick_params(axis='both', labelsize=7)
    ax.spines['top'].set_visible(False)
    ax.spines['right'].set_visible(False)
    ax.spines['left'].set_color('#CCCCCC')
    ax.spines['bottom'].set_color('#CCCCCC')

    if cagr_text:
        ax.text(0.98, 0.95, cagr_text, transform=ax.transAxes, fontsize=7,
                ha='right', va='top', fontfamily='sans-serif',
                bbox=dict(boxstyle='round,pad=0.3', facecolor='#E8F5E9', edgecolor='none'))

    plt.tight_layout()
    buf = BytesIO()
    fig.savefig(buf, format='png', dpi=200, bbox_inches='tight',
                transparent=True, pad_inches=0.05)
    buf.seek(0)
    plt.close(fig)
    return buf

# ══════════════════════════════════════════════════════════════════
# TABLE BORDER HELPERS — clean, borderless IB-style table
# ══════════════════════════════════════════════════════════════════
def _ensure_tcPr(cell):
    tc = cell._tc
    tcPr = tc.find(qn('a:tcPr'))
    if tcPr is None:
        tcPr = etree.SubElement(tc, qn('a:tcPr'))
    return tcPr

def _clear_borders(cell):
    """Remove all borders from a table cell."""
    tcPr = _ensure_tcPr(cell)
    for side in ('lnL', 'lnR', 'lnT', 'lnB'):
        el = tcPr.find(qn(f'a:{side}'))
        if el is not None:
            tcPr.remove(el)
        ln = etree.SubElement(tcPr, qn(f'a:{side}'))
        etree.SubElement(ln, qn('a:noFill'))

def _add_border(cell, side, hex_color, width=6350):
    """Add a colored border. width in EMU: 6350=0.5pt, 12700=1pt."""
    tcPr = _ensure_tcPr(cell)
    el = tcPr.find(qn(f'a:{side}'))
    if el is not None:
        tcPr.remove(el)
    ln = etree.SubElement(tcPr, qn(f'a:{side}'))
    ln.set('w', str(width))
    sf = etree.SubElement(ln, qn('a:solidFill'))
    sc = etree.SubElement(sf, qn('a:srgbClr'))
    sc.set('val', hex_color)

def _fmt_text(cell, text, sz=6, bold=False, italic=False, color=BLACK, align=PP_ALIGN.LEFT):
    """Format a table cell's text compactly."""
    cell.text = text
    for p in cell.text_frame.paragraphs:
        p.font.size = Pt(sz); p.font.bold = bold; p.font.italic = italic
        p.font.color.rgb = color; p.font.name = "Calibri"; p.alignment = align
        p.space_before = Pt(0); p.space_after = Pt(0)

# ══════════════════════════════════════════════════════════════════
# BUILD PRESENTATION
# ══════════════════════════════════════════════════════════════════
def build():
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    slide_layout = prs.slide_layouts[6]  # blank layout
    slide = prs.slides.add_slide(slide_layout)

    # ─── HEADER BAR ───────────────────────────────────────────────
    add_rect(slide, 0, 0, SLIDE_W.inches, HEADER_H, GREEN_DARK)
    add_textbox(slide, MARGIN + 0.05, 0.1, 9, 0.4,
                f"{COMPANY_NAME} at a glance",
                font_size=20, bold=True, color=WHITE)
    # Logo (text fallback — replace with add_picture for actual logo)
    add_textbox(slide, SLIDE_W.inches - 3.2, 0.08, 3, 0.4,
                LOGO_TEXT, font_size=14, bold=True, color=WHITE,
                align=PP_ALIGN.RIGHT)

    # ─── LEFT COLUMN: MANAGEMENT ──────────────────────────────────
    y = CONTENT_T
    add_section_title(slide, LEFT_X, y, LEFT_W, "Key management")
    y += 0.22

    for name, title in MANAGEMENT:
        # Photo placeholder
        placeholder = add_rect(slide, LEFT_X, y, 0.35, 0.35, GREEN_BG)
        # Name and title
        add_textbox(slide, LEFT_X + 0.42, y - 0.02, LEFT_W - 0.45, 0.18,
                    name, font_size=7.5, bold=True, color=BLACK)
        add_textbox(slide, LEFT_X + 0.42, y + 0.13, LEFT_W - 0.45, 0.18,
                    title, font_size=6.5, italic=True, color=GRAY)
        y += 0.42

    # ─── LEFT COLUMN: KEY METRICS ─────────────────────────────────
    y += 0.08
    add_section_title(slide, LEFT_X, y, LEFT_W, "Key info and KPIs(1)")
    y += 0.22

    for value, label in KEY_METRICS:
        add_textbox(slide, LEFT_X, y, LEFT_W, 0.18,
                    value, font_size=12, bold=True, color=GREEN_DARK)
        add_textbox(slide, LEFT_X, y + 0.17, LEFT_W, 0.13,
                    label, font_size=6.5, color=GRAY)
        y += 0.35

    # ─── LEFT COLUMN: SHAREHOLDING ────────────────────────────────
    y += 0.06
    add_section_title(slide, LEFT_X, y, LEFT_W, "Shareholding structure(2)")
    y += 0.22

    sh_labels = [s[0] for s in SHAREHOLDERS]
    sh_sizes  = [s[1] for s in SHAREHOLDERS]
    sh_colors = [s[2] for s in SHAREHOLDERS]
    pie_buf = make_pie_chart(sh_labels, sh_sizes, sh_colors, figsize=(2.2, 1.2))
    slide.shapes.add_picture(pie_buf, Inches(LEFT_X), Inches(y), Inches(LEFT_W), Inches(1.1))

    # ─── CENTER COLUMN: OVERVIEW ──────────────────────────────────
    add_section_title(slide, CENTER_X, CONTENT_T, CENTER_W, "Business overview")

    txBox = slide.shapes.add_textbox(
        Inches(CENTER_X), Inches(CONTENT_T + 0.22),
        Inches(CENTER_W), Inches(ZOOM_T - CONTENT_T - 0.35)
    )
    tf = txBox.text_frame
    tf.word_wrap = True
    tf.auto_size = None

    for i, (bold_part, rest) in enumerate(OVERVIEW_BULLETS):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_before = Pt(3)
        p.space_after = Pt(2)
        p.level = 0
        p.font.size = Pt(7.5)
        p.font.name = "Calibri"

        # Green bullet square
        run_bullet = p.add_run()
        run_bullet.text = "■ "
        run_bullet.font.size = Pt(5)
        run_bullet.font.color.rgb = GREEN_DARK
        run_bullet.font.name = "Calibri"

        # Bold intro
        run_bold = p.add_run()
        run_bold.text = bold_part + " "
        run_bold.font.size = Pt(7)
        run_bold.font.bold = True
        run_bold.font.name = "Calibri"
        run_bold.font.color.rgb = BLACK

        # Rest of text
        run_text = p.add_run()
        run_text.text = rest
        run_text.font.size = Pt(7)
        run_text.font.name = "Calibri"
        run_text.font.color.rgb = BLACK

    # ─── RIGHT COLUMN: FINANCIAL TABLE (compact, clean borders) ───
    add_section_title(slide, RIGHT_X, CONTENT_T, RIGHT_W,
                      f"{COMPANY_SHORT} — Key financials")

    n_cols = len(FIN_TABLE_HEADER)
    n_rows = len(FIN_TABLE_ROWS) + 1  # +1 for header
    table_h = 3.1  # fixed height — must fit above zoom panels

    table_shape = slide.shapes.add_table(
        n_rows, n_cols,
        Inches(RIGHT_X), Inches(CONTENT_T + 0.22),
        Inches(RIGHT_W), Inches(table_h)
    )
    table = table_shape.table

    # Disable all default table styling
    tblPr = table._tbl.tblPr
    for attr in ('firstRow', 'lastRow', 'firstCol', 'lastCol', 'bandRow', 'bandCol'):
        tblPr.set(attr, '0')
    for child in list(tblPr):
        if 'tblStyle' in child.tag:
            tblPr.remove(child)

    # Column widths
    label_w = 1.9
    data_w = (RIGHT_W - label_w) / (n_cols - 1)
    table.columns[0].width = Inches(label_w)
    for i in range(1, n_cols):
        table.columns[i].width = Inches(data_w)

    # Clear ALL borders, set very tight margins — NO explicit row heights
    # (let the table shape height control row distribution)
    CELL_PAD_V = Emu(3200)   # ~0.0035" vertical padding
    CELL_PAD_H = Emu(18000)  # ~0.02" horizontal padding
    for ri in range(n_rows):
        for ci in range(n_cols):
            cell = table.cell(ri, ci)
            _clear_borders(cell)
            cell.margin_top = CELL_PAD_V
            cell.margin_bottom = CELL_PAD_V
            cell.margin_left = CELL_PAD_H
            cell.margin_right = CELL_PAD_H
            cell.fill.background()

    # Header row
    FSZ = 7  # table font size
    for c, text in enumerate(FIN_TABLE_HEADER):
        cell = table.cell(0, c)
        cell.fill.solid()
        cell.fill.fore_color.rgb = GREEN_DARK if c < n_cols - 1 else GREEN_MID
        _fmt_text(cell, text, sz=FSZ, bold=True, color=WHITE,
                  align=PP_ALIGN.RIGHT if c > 0 else PP_ALIGN.LEFT)
        _add_border(cell, 'lnB', '00583D', 12700)

    # Data rows
    for r, (metric, values, section, is_bold) in enumerate(FIN_TABLE_ROWS):
        idx = r + 1
        c0 = table.cell(idx, 0)

        if section == "section":
            _fmt_text(c0, metric, sz=FSZ, bold=True, italic=True, color=GREEN_MID)
            for ci in range(n_cols):
                _add_border(table.cell(idx, ci), 'lnB', 'CCCCCC', 6350)
        elif is_bold:
            _fmt_text(c0, metric, sz=FSZ, bold=True, color=BLACK)
            for ci in range(n_cols):
                _add_border(table.cell(idx, ci), 'lnT', 'AAAAAA', 6350)
                _add_border(table.cell(idx, ci), 'lnB', 'AAAAAA', 6350)
        else:
            _fmt_text(c0, metric, sz=FSZ, color=BLACK)
            for ci in range(n_cols):
                _add_border(table.cell(idx, ci), 'lnB', 'E0E0E0', 3175)

        for c, val in enumerate(values):
            cell = table.cell(idx, c + 1)
            if val == "n.m.":
                _fmt_text(cell, "n.m.", sz=FSZ, italic=True, color=LIGHT_GRAY, align=PP_ALIGN.RIGHT)
            else:
                _fmt_text(cell, str(val), sz=FSZ, bold=is_bold,
                          color=BLACK, align=PP_ALIGN.RIGHT)
            if c == len(values) - 1 and val and val not in ("", "n.m."):
                cell.fill.solid()
                cell.fill.fore_color.rgb = GREEN_BG

    # ─── SEPARATOR LINE ──────────────────────────────────────────
    line = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(MARGIN), Inches(ZOOM_T - 0.06),
        Inches(SLIDE_W.inches - 2 * MARGIN), Inches(0.01)
    )
    line.fill.solid()
    line.fill.fore_color.rgb = LIGHT_GRAY
    line.line.fill.background()

    # ─── ZOOM 1 ──────────────────────────────────────────────────
    add_section_title(slide, ZOOM1_X, ZOOM_T, ZOOM1_W, ZOOM1_TITLE)

    # Example: dual pie chart (Loans & Deposits breakdown)
    if ZOOM1_TYPE == "dual_pie":
        loans_buf = make_pie_chart(
            ["Mortgage loans", "Term loans", "Consumer loans"],
            [96, 3, 1],
            [MPL_COLORS[0], MPL_COLORS[2], MPL_COLORS[4]],
            figsize=(2.2, 1.5)
        )
        slide.shapes.add_picture(loans_buf,
            Inches(ZOOM1_X), Inches(ZOOM_T + 0.25),
            Inches(ZOOM1_W / 2 - 0.1), Inches(ZOOM_H - 0.35))

        deps_buf = make_pie_chart(
            ["Regulated savings", "Fixed-term", "Demand deposits", "Other"],
            [62, 16, 15, 7],
            [MPL_COLORS[0], MPL_COLORS[1], MPL_COLORS[2], MPL_COLORS[4]],
            figsize=(2.2, 1.5)
        )
        slide.shapes.add_picture(deps_buf,
            Inches(ZOOM1_X + ZOOM1_W / 2 + 0.1), Inches(ZOOM_T + 0.25),
            Inches(ZOOM1_W / 2 - 0.1), Inches(ZOOM_H - 0.35))

    elif ZOOM1_TYPE == "bar":
        bar_buf = make_bar_chart(
            ["2020", "2021", "2022", "2023", "2024"],
            [26, 30, 31, 36, 31],
            cagr_text="CAGR '20-'24: +4.5%",
            figsize=(5.5, 2.0)
        )
        slide.shapes.add_picture(bar_buf,
            Inches(ZOOM1_X), Inches(ZOOM_T + 0.25),
            Inches(ZOOM1_W), Inches(ZOOM_H - 0.35))

    # ─── ZOOM 2 ──────────────────────────────────────────────────
    add_section_title(slide, ZOOM2_X, ZOOM_T, ZOOM2_W, ZOOM2_TITLE)

    if ZOOM2_TYPE == "org_chart":
        # Simple org chart using text boxes and shapes
        org_top = ZOOM_T + 0.3
        parent_w = 2.2
        parent_h = 0.35
        parent_x = ZOOM2_X + (ZOOM2_W - parent_w) / 2

        # Parent node
        parent = add_rect(slide, parent_x, org_top, parent_w, parent_h, GREEN_DARK)
        add_textbox(slide, parent_x, org_top + 0.02, parent_w, parent_h - 0.04,
                    "Sample Holding NV\n🇧🇪 Belgium",
                    font_size=7, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

        # Connector line
        add_rect(slide, parent_x + parent_w/2, org_top + parent_h,
                 0.01, 0.2, LIGHT_GRAY)

        # Horizontal line
        child_spacing = 2.0
        n_children = 3
        hline_w = child_spacing * (n_children - 1) + 0.01
        hline_x = ZOOM2_X + (ZOOM2_W - hline_w) / 2
        add_rect(slide, hline_x, org_top + parent_h + 0.2, hline_w, 0.01, LIGHT_GRAY)

        # Child nodes
        children = [
            ("Sample Bank NV", "Banking", GREEN_MID, "99.99%"),
            ("Sample Insurance NV", "Insurance", GREEN_ACC, "99.99%"),
            ("Sample Asset Mgmt SA", "Asset Mgmt", RGBColor(0x6C, 0x75, 0x7D), "74.99%"),
        ]
        child_w = 1.8
        child_h = 0.4
        child_top = org_top + parent_h + 0.35

        for i, (name, sub_type, color, pct) in enumerate(children):
            cx = hline_x + i * child_spacing - child_w/2 + 0.01
            # Vertical connector
            add_rect(slide, hline_x + i * child_spacing, org_top + parent_h + 0.2,
                     0.01, 0.15, LIGHT_GRAY)
            # Ownership %
            add_textbox(slide, cx, child_top - 0.15, child_w, 0.13,
                        pct, font_size=6, bold=True, color=GRAY, align=PP_ALIGN.CENTER)
            # Node box
            add_rect(slide, cx, child_top, child_w, child_h, color)
            add_textbox(slide, cx, child_top + 0.02, child_w, child_h - 0.04,
                        f"{name}\n{sub_type}",
                        font_size=6.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

    elif ZOOM2_TYPE == "pie":
        # Generic pie chart
        pie_buf = make_pie_chart(
            ["Segment A", "Segment B", "Segment C"],
            [65, 20, 15],
            MPL_COLORS[:3],
            figsize=(3, 2)
        )
        slide.shapes.add_picture(pie_buf,
            Inches(ZOOM2_X + 0.5), Inches(ZOOM_T + 0.3),
            Inches(ZOOM2_W - 1), Inches(ZOOM_H - 0.5))

    elif ZOOM2_TYPE == "timeline":
        # Horizontal timeline using shapes
        tl_top = ZOOM_T + 0.7
        tl_y = tl_top + 0.6
        # Main line
        add_rect(slide, ZOOM2_X + 0.2, tl_y, ZOOM2_W - 0.4, 0.02, GREEN_DARK)
        events = [
            ("1917", "Founded as\nBarclays branch"),
            ("2005", "Acquisition of\nING subsidiaries"),
            ("2017", "PE acquisition\nby AnaCap"),
            ("2021", "Acquisition of\nCholet Dupont"),
        ]
        ev_spacing = (ZOOM2_W - 0.6) / (len(events) - 1)
        for i, (year, desc) in enumerate(events):
            ex = ZOOM2_X + 0.3 + i * ev_spacing
            # Dot
            dot = add_rect(slide, ex - 0.04, tl_y - 0.04, 0.08, 0.08, GREEN_DARK)
            # Year
            add_textbox(slide, ex - 0.4, tl_y - 0.25, 0.8, 0.18,
                        year, font_size=7, bold=True, color=GREEN_DARK, align=PP_ALIGN.CENTER)
            # Description (alternate above/below)
            desc_y = tl_y + 0.12 if i % 2 == 0 else tl_y - 0.65
            tb = add_textbox(slide, ex - 0.55, desc_y, 1.1, 0.45,
                             desc, font_size=6, color=GRAY, align=PP_ALIGN.CENTER)

    # ─── NOTES ────────────────────────────────────────────────────
    add_textbox(slide, MARGIN, NOTES_T, SLIDE_W.inches - 2 * MARGIN, NOTES_H,
                NOTES_TEXT, font_size=5.5, color=GRAY)

    # ─── FOOTER BAR (BNP Paribas style) ──────────────────────────
    _add_footer(slide, page="1")

    # ─── SLIDE 2 — MINI-BANDEAU SUMMARY ──────────────────────────
    slide2 = prs.slides.add_slide(prs.slide_layouts[6])
    _build_mini_bandeau(slide2)

    return prs


# ══════════════════════════════════════════════════════════════════
# SHARED FOOTER
# ══════════════════════════════════════════════════════════════════
def _add_footer(slide, page="1"):
    add_rect(slide, 0, FOOTER_T, SLIDE_W.inches, FOOTER_H, GREEN_DARK)
    tb_l = slide.shapes.add_textbox(Inches(MARGIN + 0.05), Inches(FOOTER_T + 0.06), Inches(5), Inches(0.22))
    tf_l = tb_l.text_frame; tf_l.word_wrap = False
    p_l = tf_l.paragraphs[0]
    r_bnp = p_l.add_run(); r_bnp.text = "BNP PARIBAS"; r_bnp.font.size = Pt(8)
    r_bnp.font.bold = True; r_bnp.font.color.rgb = WHITE; r_bnp.font.name = "Calibri"
    r_tag = p_l.add_run(); r_tag.text = "    The bank for a changing world"
    r_tag.font.size = Pt(6.5); r_tag.font.color.rgb = RGBColor(0xCC, 0xCC, 0xCC); r_tag.font.name = "Calibri"
    add_textbox(slide, SLIDE_W.inches - 5, FOOTER_T + 0.06, 4.7, 0.22,
                f"{FOOTER_TEXT}   |   {COMPANY_SHORT}   |   {PROFILE_DATE}   |   {page}",
                font_size=6.5, color=RGBColor(0xCC, 0xCC, 0xCC), align=PP_ALIGN.RIGHT)


# ══════════════════════════════════════════════════════════════════
# SLIDE 2 — MINI-BANDEAU (summary card, for mobile / email)
# ══════════════════════════════════════════════════════════════════
def _build_mini_bandeau(slide):
    """Single horizontal band with logo / HQ / stakeholder / shareholding
    / structure bullets / KPI grid (6 boxes). No header bar, only footer."""

    # Top title
    add_textbox(slide, MARGIN, 0.45, SLIDE_W.inches - 2 * MARGIN, 0.35,
                f"{COMPANY_NAME} — Key facts at a glance",
                font_size=16, bold=True, color=GREEN_DARK)
    add_textbox(slide, MARGIN, 0.85, SLIDE_W.inches - 2 * MARGIN, 0.22,
                f"As of FY24   |   {PROFILE_DATE}",
                font_size=8, italic=True, color=GRAY)

    # Band geometry
    BAND_T = 1.6
    BAND_H = 4.2
    inner_pad = 0.15

    # Soft outer frame (very light green fill + subtle border)
    band = add_rect(slide, MARGIN, BAND_T, SLIDE_W.inches - 2 * MARGIN, BAND_H, GREEN_BG)
    band.line.color.rgb = LIGHT_GRAY
    band.line.width = Pt(0.25)

    # Zone widths (in inches) — 5 cells left-to-right
    zone_w = [1.8, 2.0, 2.1, 2.3, 4.2]  # logo | HQ | stakeholder | shareholding | KPIs
    gutter = 0.10
    total = sum(zone_w) + gutter * (len(zone_w) - 1)
    zone_x = [MARGIN + inner_pad]
    for w in zone_w[:-1]:
        zone_x.append(zone_x[-1] + w + gutter)

    zy = BAND_T + inner_pad
    zh = BAND_H - 2 * inner_pad

    # Zone 1 — Logo placeholder + country
    add_rect(slide, zone_x[0] + 0.15, zy + 0.35, zone_w[0] - 0.3, 1.2, WHITE)
    add_textbox(slide, zone_x[0], zy + 0.7, zone_w[0], 0.55,
                LOGO_TEXT, font_size=15, bold=True, color=GREEN_DARK, align=PP_ALIGN.CENTER)
    add_textbox(slide, zone_x[0], zy + zh - 1.2, zone_w[0], 0.3,
                COMPANY_SHORT, font_size=10, bold=True, color=BLACK, align=PP_ALIGN.CENTER)
    add_textbox(slide, zone_x[0], zy + zh - 0.85, zone_w[0], 0.25,
                "Belgium", font_size=8, italic=True, color=GRAY, align=PP_ALIGN.CENTER)

    # Zone 2 — HQ / founded / employees / regulator
    _bandeau_section_title(slide, zone_x[1], zy, zone_w[1], "Head office")
    facts = [BANDEAU_HQ, BANDEAU_FOUNDED, BANDEAU_EMPLOYEES, BANDEAU_REGULATOR]
    fy = zy + 0.38
    for f in facts:
        add_textbox(slide, zone_x[1], fy, zone_w[1], 0.22,
                    "• " + f, font_size=8, color=BLACK)
        fy += 0.32

    # Zone 3 — Main stakeholder(s)
    _bandeau_section_title(slide, zone_x[2], zy, zone_w[2], "Main stakeholder")
    add_textbox(slide, zone_x[2], zy + 0.42, zone_w[2], 0.25,
                BANDEAU_STAKEHOLDER_NAME, font_size=10, bold=True, color=BLACK)
    add_textbox(slide, zone_x[2], zy + 0.65, zone_w[2], 0.22,
                BANDEAU_STAKEHOLDER_TITLE, font_size=7.5, italic=True, color=GRAY)
    add_textbox(slide, zone_x[2], zy + 1.05, zone_w[2], 0.25,
                BANDEAU_STAKEHOLDER2_NAME, font_size=9, bold=True, color=BLACK)
    add_textbox(slide, zone_x[2], zy + 1.28, zone_w[2], 0.22,
                BANDEAU_STAKEHOLDER2_TITLE, font_size=7.5, italic=True, color=GRAY)
    # Structure bullets below
    add_textbox(slide, zone_x[2], zy + 1.7, zone_w[2], 0.22,
                "Structure", font_size=7.5, bold=True, italic=True, color=GREEN_DARK)
    sy = zy + 1.95
    for b in BANDEAU_STRUCTURE_BULLETS:
        add_textbox(slide, zone_x[2], sy, zone_w[2], 0.5,
                    "▸ " + b, font_size=6.5, color=BLACK)
        sy += 0.48

    # Zone 4 — Shareholding (small pie)
    _bandeau_section_title(slide, zone_x[3], zy, zone_w[3], "Shareholding")
    sh_labels = [s[0] for s in SHAREHOLDERS]
    sh_sizes  = [s[1] for s in SHAREHOLDERS]
    sh_colors = [s[2] for s in SHAREHOLDERS]
    pie_buf = make_pie_chart(sh_labels, sh_sizes, sh_colors, figsize=(2.0, 1.5))
    slide.shapes.add_picture(pie_buf,
                             Inches(zone_x[3]), Inches(zy + 0.35),
                             Inches(zone_w[3]), Inches(zh - 0.5))

    # Zone 5 — KPI grid (3 cols x 2 rows) with last-FY key metrics
    _bandeau_section_title(slide, zone_x[4], zy, zone_w[4], "Key KPIs — last FY")
    kpi_t = zy + 0.4
    kpi_h = (zh - 0.5) / 2
    kpi_w = (zone_w[4] - 0.1 * 2) / 3
    for i, (val, cap) in enumerate(BANDEAU_KPIS):
        r, c = divmod(i, 3)
        kx = zone_x[4] + c * (kpi_w + 0.1)
        ky = kpi_t + r * (kpi_h + 0.05)
        box = add_rect(slide, kx, ky, kpi_w, kpi_h - 0.1, WHITE)
        box.line.color.rgb = LIGHT_GRAY
        box.line.width = Pt(0.25)
        add_textbox(slide, kx, ky + 0.12, kpi_w, 0.4,
                    val, font_size=18, bold=True, color=GREEN_DARK, align=PP_ALIGN.CENTER)
        add_textbox(slide, kx, ky + 0.6, kpi_w, 0.3,
                    cap, font_size=7, color=GRAY, align=PP_ALIGN.CENTER)

    # Notes below band
    add_textbox(slide, MARGIN, BAND_T + BAND_H + 0.1, SLIDE_W.inches - 2 * MARGIN, 0.2,
                "Key figures in €m unless indicated. Sources: Company annual reports, Pillar 3 disclosures.",
                font_size=6, italic=True, color=GRAY)

    # Footer
    _add_footer(slide, page="2")


def _bandeau_section_title(slide, left, top, width, text):
    return add_textbox(slide, left, top, width, 0.25, text,
                       font_size=9, bold=True, italic=True, color=GREEN_DARK)


# ══════════════════════════════════════════════════════════════════
# PPTX CLEANUP — strip printerSettings & binary cruft
# ══════════════════════════════════════════════════════════════════
def clean_pptx(filepath):
    """Remove printerSettings.bin and other binary cruft that can
    trigger VBA/add-in errors when opening the PPTX."""
    import zipfile, re, shutil
    tmp = filepath + '.tmp'
    with zipfile.ZipFile(filepath, 'r') as zin:
        with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if 'printerSettings' in item.filename:
                    continue
                data = zin.read(item.filename)
                if item.filename == 'ppt/_rels/presentation.xml.rels':
                    data = re.sub(
                        rb'<Relationship[^>]*printerSettings[^>]*/>', b'', data)
                if item.filename == '[Content_Types].xml':
                    data = re.sub(
                        rb'<Default Extension="bin"[^>]*/>', b'', data)
                zout.writestr(item, data)
    shutil.move(tmp, filepath)


# ══════════════════════════════════════════════════════════════════
# PPTX → PDF (LibreOffice headless)
# ══════════════════════════════════════════════════════════════════
def pptx_to_pdf(pptx_path):
    """Convert a PPTX to PDF using LibreOffice headless. Returns PDF path.

    Requires LibreOffice (with Impress) + Java runtime:
      macOS:   brew install --cask libreoffice
      Debian:  apt install libreoffice-impress default-jre-headless
    """
    import subprocess, os, tempfile
    pptx_path = os.path.abspath(pptx_path)
    out_dir = os.path.dirname(pptx_path)
    pdf_path = os.path.splitext(pptx_path)[0] + ".pdf"
    # Isolated user profile prevents lock conflicts when LO is run concurrently
    with tempfile.TemporaryDirectory(prefix="lo-profile-") as profile_dir:
        subprocess.run(
            ["libreoffice", "--headless",
             f"-env:UserInstallation=file://{profile_dir}",
             "--convert-to", "pdf", "--outdir", out_dir, pptx_path],
            check=True, timeout=180,
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
        )
    return pdf_path


# ══════════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════════
if __name__ == "__main__":
    prs = build()
    prs.save(OUTPUT_PATH)
    clean_pptx(OUTPUT_PATH)
    print(f"Profile saved to: {OUTPUT_PATH}")
    try:
        pdf = pptx_to_pdf(OUTPUT_PATH)
        print(f"PDF saved to:     {pdf}")
    except Exception as e:
        print(f"PDF export skipped ({e}); ensure LibreOffice is installed.")
