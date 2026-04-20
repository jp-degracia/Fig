#!/usr/bin/env python3
"""Milleis Banque (Group) — Profile Generation Script
Generates: Excel audit trail + PowerPoint 1-pager slide
"""

import os, sys, re, shutil, zipfile
from io import BytesIO
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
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
import numpy as np

# ══════════════════════════════════════════════════════════════
# DIRECTORIES
# ══════════════════════════════════════════════════════════════
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
OUTPUT_DIR = SCRIPT_DIR
os.makedirs(OUTPUT_DIR, exist_ok=True)

# ══════════════════════════════════════════════════════════════
# COLORS
# ══════════════════════════════════════════════════════════════
# Hex for openpyxl (BNP Paribas palette)
XL_GREEN_DARK = "00583D"
XL_GREEN_MID  = "00915A"
XL_GREEN_BG   = "E8F5E9"
XL_WHITE      = "FFFFFF"
XL_GRAY       = "F5F5F5"
XL_RED        = "C0392B"
XL_BLUE       = "0563C1"
XL_BLACK      = "1A1A1A"

# RGB for python-pptx
PP_GREEN_DARK = RGBColor(0x00, 0x58, 0x3D)
PP_GREEN_MID  = RGBColor(0x00, 0x91, 0x5A)
PP_GREEN_ACC  = RGBColor(0x40, 0x91, 0x6C)
PP_GREEN_BG   = RGBColor(0xE8, 0xF5, 0xE9)
PP_GREEN_LT   = RGBColor(0xB7, 0xE4, 0xC7)
PP_WHITE      = RGBColor(0xFF, 0xFF, 0xFF)
PP_BLACK      = RGBColor(0x1A, 0x1A, 0x1A)
PP_GRAY       = RGBColor(0x66, 0x66, 0x66)
PP_LGRAY      = RGBColor(0xBB, 0xBB, 0xBB)

MPL = ['#00583D', '#00915A', '#40916C', '#52B788', '#B7E4C7', '#D8F3DC']

# ══════════════════════════════════════════════════════════════
# EXCEL STYLES
# ══════════════════════════════════════════════════════════════
H_FONT  = Font(name="Calibri", size=10, bold=True, color=XL_WHITE)
H_FILL  = PatternFill(start_color=XL_GREEN_DARK, end_color=XL_GREEN_DARK, fill_type="solid")
S_FONT  = Font(name="Calibri", size=9, bold=True, italic=True, color=XL_GREEN_MID)
D_FONT  = Font(name="Calibri", size=9, color=XL_BLACK)
B_FONT  = Font(name="Calibri", size=9, bold=True, color=XL_BLACK)
SRC_FONT = Font(name="Calibri", size=8, color=XL_BLUE)
NEG_FONT = Font(name="Calibri", size=9, color=XL_RED)
NEG_BOLD = Font(name="Calibri", size=9, bold=True, color=XL_RED)
CAGR_FILL = PatternFill(start_color=XL_GREEN_BG, end_color=XL_GREEN_BG, fill_type="solid")
THIN_B  = Border(bottom=Side(style="thin", color="CCCCCC"))
SUB_B   = Border(top=Side(style="thin", color=XL_BLACK), bottom=Side(style="thin", color="CCCCCC"))
HDR_B   = Border(bottom=Side(style="medium", color=XL_GREEN_DARK))
C_ALIGN = Alignment(horizontal="center", vertical="center")
R_ALIGN = Alignment(horizontal="right", vertical="center")
L_ALIGN = Alignment(horizontal="left", vertical="center")

def col(n):
    return get_column_letter(n)


# ══════════════════════════════════════════════════════════════
# EXCEL GENERATION
# ══════════════════════════════════════════════════════════════
def build_excel():
    wb = Workbook()
    ws = wb.active
    ws.title = "Financials"
    ws.sheet_properties.tabColor = XL_GREEN_DARK

    YEARS = ["2021a", "2022a", "2023a", "2024a"]
    headers = ["Metric", "Source"] + YEARS + ["CAGR /\nDelta"]
    NC = len(headers)  # 7
    FC = 3  # first data col (C)
    LC = 6  # last data col (F)
    CC = 7  # CAGR col (G)

    # Title
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=NC)
    c = ws.cell(1, 1, "Milleis Banque (Group) — Financial Audit Trail (€m, FYE 31/12)")
    c.font = Font(name="Calibri", size=12, bold=True, color=XL_GREEN_DARK)

    # Headers
    for i, h in enumerate(headers, 1):
        c = ws.cell(2, i, h)
        c.font = H_FONT; c.fill = H_FILL; c.border = HDR_B
        c.alignment = C_ALIGN if i > 2 else L_ALIGN

    r = 3  # current row

    def section(label):
        nonlocal r
        c = ws.cell(r, 1, label)
        c.font = S_FONT
        for j in range(1, NC + 1):
            ws.cell(r, j).border = Border(bottom=Side(style="dotted", color="CCCCCC"))
        r += 1

    def data_row(metric, source, vals, bold=False, sub=False, fmt='#,##0;(#,##0)'):
        nonlocal r
        ws.cell(r, 1, metric).font = B_FONT if bold or sub else D_FONT
        ws.cell(r, 1).alignment = L_ALIGN
        ws.cell(r, 2, source).font = SRC_FONT
        ws.cell(r, 2).alignment = L_ALIGN
        for i, v in enumerate(vals):
            c = ws.cell(r, FC + i, v)
            c.alignment = R_ALIGN
            c.number_format = fmt
            if isinstance(v, (int, float)) and v < 0:
                c.font = NEG_BOLD if bold else NEG_FONT
            else:
                c.font = B_FONT if bold or sub else D_FONT
        border = SUB_B if sub else THIN_B
        for j in range(1, NC + 1):
            ws.cell(r, j).border = border
        return r

    def cagr(row, n=3, fmt='0.0%'):
        f = f'=({col(LC)}{row}/{col(FC)}{row})^(1/{n})-1'
        c = ws.cell(row, CC, f)
        c.number_format = fmt; c.fill = CAGR_FILL; c.alignment = R_ALIGN; c.font = B_FONT

    def delta(row, fmt='0.0"pp"'):
        f = f'={col(LC)}{row}-{col(FC)}{row}'
        c = ws.cell(row, CC, f)
        c.number_format = fmt; c.fill = CAGR_FILL; c.alignment = R_ALIGN; c.font = B_FONT

    def na_cagr(row, text="n.m."):
        c = ws.cell(row, CC, text)
        c.font = Font(name="Calibri", size=9, italic=True, color="999999")
        c.fill = CAGR_FILL; c.alignment = R_ALIGN

    # ── P&L SECTION (Statutory - Milleis Banque SA) ──────────
    section("P&L (Statutory — Milleis Banque SA)")

    # Net interest income (NII = Interest income + Interest expense)
    # 2021: 22,338 - 9,492 = 12,846 → 12.8m
    # 2022: 27,168 - 13,429 = 13,739 → 13.7m
    # 2023: 35,923 - 23,500 = 12,423 → 12.4m
    r_nii = data_row("Net interest income", "Pappers / Comptes sociaux",
                     [12.8, 13.7, 12.4, None])
    na_cagr(r_nii, "n.a."); r += 1

    # Interest income (gross)
    r_ii = data_row("  o/w Interest income", "Comptes sociaux R1",
                    [22.3, 27.2, 35.9, None])
    na_cagr(r_ii, "n.a."); r += 1

    # Interest expense
    r_ie = data_row("  o/w Interest expense", "Comptes sociaux R2",
                    [-9.5, -13.4, -23.5, None])
    na_cagr(r_ie, "n.a."); r += 1

    # NBI (Group level) - only available 2023-2024
    r_nbi = data_row("NBI / Total income (Group)", "DPEF 2023, Press",
                     [None, None, 150.4, 150.0])
    na_cagr(r_nbi, "n.m."); r += 1

    # Normalized PBT (Group level)
    r_npbt = data_row("Normalized pre-tax result (Group)", "DPEF 2023 p.5",
                      [None, None, 17.1, None])
    na_cagr(r_npbt, "n.a."); r += 1

    # Net result (statutory)
    r_ni = data_row("Net result (statutory)", "Pappers / Comptes sociaux",
                    [-71.3, 0.04, -100.6, None], bold=True)
    na_cagr(r_ni, "n.m."); r += 1

    r += 1  # blank row

    # ── BALANCE SHEET (Statutory - Milleis Banque SA) ────────
    section("Balance sheet (Statutory — Milleis Banque SA)")

    r_ta = data_row("Total assets", "Comptes sociaux A3",
                    [2386, 2302, 2287, None])
    na_cagr(r_ta, "n.a."); r += 1

    r_loans = data_row("Customer loans", "Comptes sociaux A2",
                       [1516, 1062, None, None])
    na_cagr(r_loans, "n.a."); r += 1

    r_dep = data_row("Customer deposits", "Comptes sociaux P2",
                     [2260, 2056, 1896, None])
    na_cagr(r_dep, "n.a."); r += 1

    r_ib_claims = data_row("Interbank claims", "Comptes sociaux A1",
                           [871, 157, None, None])
    na_cagr(r_ib_claims, "n.a."); r += 1

    r_cap = data_row("Share capital", "Comptes sociaux P3",
                     [55.3, 55.3, 135.7, None])
    na_cagr(r_cap, "n.a."); r += 1

    r_eq = data_row("Total equity (statutory)", "Computed from P3-P8",
                    [125, 127, 171, None])
    na_cagr(r_eq, "n.a."); r += 1

    r_geq = data_row("Total equity (Group)", "DPEF 2023 p.5",
                     [None, None, 217, None])
    na_cagr(r_geq, "n.a."); r += 1

    r += 1

    # ── AuM & CONSOLIDATED REGULATORY ────────────────────────
    section("AuM & Regulatory (CFHM Milleis consolidated)")

    r_aum = data_row("Assets under management (€bn)", "AnaCap PR, DPEF, Press",
                     [8.0, 9.0, 12.5, 12.6], fmt='#,##0.0')
    cagr(r_aum, 3, '0.0%'); r += 1

    r_cet1 = data_row("CET1 capital", "Pillar 3 2024 p.5",
                      [None, None, 139, 142])
    na_cagr(r_cet1, "n.a."); r += 1

    r_rwa = data_row("Risk-weighted assets (RWA)", "Pillar 3 2024 p.5",
                     [None, None, 827, 799])
    na_cagr(r_rwa, "n.a."); r += 1

    r += 1

    # ── KPIs ─────────────────────────────────────────────────
    section("KPIs")

    r_cet1r = data_row("CET1 ratio", "Pillar 3 2024 p.5",
                       [None, None, 0.1682, 0.1778], fmt='0.0%')
    delta(r_cet1r); r += 1

    r_lev = data_row("Leverage ratio", "Pillar 3 2024 p.5",
                     [None, None, 0.0557, 0.0577], fmt='0.0%')
    delta(r_lev); r += 1

    r_lcr = data_row("LCR", "Pillar 3 2024 p.5",
                     [None, None, 1.7035, 2.3914], fmt='0%')
    delta(r_lcr, '0"pp"'); r += 1

    r_nsfr = data_row("NSFR", "Pillar 3 2024 p.5",
                      [None, None, 2.0041, 1.7601], fmt='0%')
    delta(r_nsfr, '0"pp"'); r += 1

    r_aumg = data_row("AuM YoY growth", "Computed",
                      [None, f'=({col(FC+1)}{r_aum}/{col(FC)}{r_aum})-1',
                       f'=({col(FC+2)}{r_aum}/{col(FC+1)}{r_aum})-1',
                       f'=({col(FC+3)}{r_aum}/{col(FC+2)}{r_aum})-1'], fmt='0.0%')
    na_cagr(r_aumg); r += 1

    # Column widths
    ws.column_dimensions['A'].width = 32
    ws.column_dimensions['B'].width = 24
    for j in range(FC, CC + 1):
        ws.column_dimensions[col(j)].width = 14
    ws.freeze_panes = "C3"

    # ─── SOURCES SHEET ───────────────────────────────────────
    ws2 = wb.create_sheet("Sources")
    ws2.sheet_properties.tabColor = XL_GREEN_MID
    src_h = ["#", "Source Name", "URL / Path", "Local File", "Date Accessed",
             "Pages / Sections", "Notes"]
    for i, h in enumerate(src_h, 1):
        c = ws2.cell(1, i, h)
        c.font = H_FONT; c.fill = H_FILL; c.border = HDR_B; c.alignment = L_ALIGN

    sources = [
        [1, "Pappers — Comptes sociaux 2020-2023",
         "pappers.fr/entreprise/milleis-banque-344748041",
         "—", "2026-04-18", "Liasses bancaires (A1-A3, P1-P9, R1-R3)",
         "Statutory accounts (French GAAP, type B - Banques)"],
        [2, "Pappers — Company info",
         "pappers.fr/entreprise/milleis-banque-344748041",
         "—", "2026-04-18", "Dirigeants, siège, capital",
         "SIREN 344748041"],
        [3, "Pillar 3 Report 2024 (CFHM Milleis)",
         "milleis.fr/files/media/Rapport-2024-Risques-Pilier3.pdf.pdf",
         "sources/pillar3-report-2024.pdf", "2026-04-18", "p. 5 (KM1 table)",
         "CET1, RWA, leverage, LCR, NSFR — consolidated group level"],
        [4, "Pillar 3 Report 2023 (CFHM Milleis)",
         "milleis.fr/files/media/Rapport-2023-Risques-Pilier3.pdf",
         "sources/pillar3-report-2023.pdf", "2026-04-18", "p. 5 (KM1 table)",
         "CET1, RWA, leverage — consolidated group level"],
        [5, "DPEF 2023 (Non-financial performance report)",
         "milleis.fr/files/media/Milleis_DPEF_2023.pdf",
         "sources/dpef-report-2023.pdf", "2026-04-18",
         "pp. 4-5 (KPIs), p. 9 (Resources)",
         "AuM €12.5bn, NBI €150.4m, Equity €217m, 694 employees"],
        [6, "AnaCap — Cholet Dupont Oudart merger PR",
         "anacap.com/news/anacap-backed-milleis-...",
         "—", "2026-04-18", "Full press release",
         "Merger completed Feb 8 2023; combined €13bn AuM, 70k clients"],
        [7, "Crédit Agricole — Acquisition PR (Jul 2025)",
         "pressroom.credit-agricole.com/...",
         "—", "2026-04-18", "Full press release",
         "LCL + CAA exclusive negotiations; €12.6bn AuM, €150m NBI 2024"],
        [8, "Dogfinance article",
         "dogfinance.com/actu/economie/deux-geants-acquierent-millieis",
         "—", "2026-04-18", "Financial overview",
         "NBI €150m, PBT €3.8m (2023), 700 employees, 1,100→700 staff reduction"],
        [9, "Milleis website — About us",
         "milleis.fr/relation-reinventee/qui-sommes-nous",
         "—", "2026-04-18", "Company overview",
         "3rd largest independent French wealth manager"],
        [10, "Pappers — Cartographie entreprise",
         "pappers.fr",
         "—", "2026-04-18", "Group structure",
         "CFHM > Milleis Banque > subsidiaries (Courtage, Patrimoine) + CDO group"],
    ]

    for i, src in enumerate(sources):
        row = i + 2
        for j, v in enumerate(src, 1):
            c = ws2.cell(row, j, v)
            c.font = D_FONT; c.alignment = L_ALIGN; c.border = THIN_B
        ws2.cell(row, 3).font = SRC_FONT

    ws2.column_dimensions['A'].width = 5
    ws2.column_dimensions['B'].width = 38
    ws2.column_dimensions['C'].width = 48
    ws2.column_dimensions['D'].width = 32
    ws2.column_dimensions['E'].width = 16
    ws2.column_dimensions['F'].width = 32
    ws2.column_dimensions['G'].width = 50

    return wb


# ══════════════════════════════════════════════════════════════
# POWERPOINT GENERATION
# ══════════════════════════════════════════════════════════════
# Slide dimensions (16:9)
SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

MARGIN   = 0.25
HEADER_H = 0.55
FOOTER_H = 0.35
CONTENT_T = 0.7
ZOOM_T   = 4.45
ZOOM_B   = 6.85
NOTES_T  = ZOOM_B + 0.05
FOOTER_T = SLIDE_H.inches - FOOTER_H

LEFT_X   = MARGIN
LEFT_W   = 1.85
CENTER_X = LEFT_X + LEFT_W + 0.15
CENTER_W = 3.95
RIGHT_X  = CENTER_X + CENTER_W + 0.15
RIGHT_W  = SLIDE_W.inches - RIGHT_X - MARGIN

ZOOM1_X  = MARGIN
ZOOM1_W  = (SLIDE_W.inches - 2 * MARGIN - 0.2) / 2
ZOOM2_X  = ZOOM1_X + ZOOM1_W + 0.2
ZOOM2_W  = ZOOM1_W
ZOOM_H   = ZOOM_B - ZOOM_T


def _ensure_tcPr(cell):
    tc = cell._tc
    tcPr = tc.find(qn('a:tcPr'))
    if tcPr is None:
        tcPr = etree.SubElement(tc, qn('a:tcPr'))
    return tcPr

def _clear_borders(cell):
    tcPr = _ensure_tcPr(cell)
    for side in ('lnL', 'lnR', 'lnT', 'lnB'):
        el = tcPr.find(qn(f'a:{side}'))
        if el is not None:
            tcPr.remove(el)
        ln = etree.SubElement(tcPr, qn(f'a:{side}'))
        etree.SubElement(ln, qn('a:noFill'))

def _add_border(cell, side, hex_color, width=6350):
    tcPr = _ensure_tcPr(cell)
    el = tcPr.find(qn(f'a:{side}'))
    if el is not None:
        tcPr.remove(el)
    ln = etree.SubElement(tcPr, qn(f'a:{side}'))
    ln.set('w', str(width))
    sf = etree.SubElement(ln, qn('a:solidFill'))
    sc = etree.SubElement(sf, qn('a:srgbClr'))
    sc.set('val', hex_color)

def _fmt_text(cell, text, sz=7, bold=False, italic=False, color=PP_BLACK,
              align=PP_ALIGN.LEFT):
    cell.text = text
    for p in cell.text_frame.paragraphs:
        p.font.size = Pt(sz); p.font.bold = bold; p.font.italic = italic
        p.font.color.rgb = color; p.font.name = "Calibri"; p.alignment = align
        p.space_before = Pt(0); p.space_after = Pt(0)


def add_rect(slide, left, top, width, height, fill_color):
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    shape.line.fill.background()
    return shape

def add_textbox(slide, left, top, width, height, text="", font_size=9,
                bold=False, italic=False, color=PP_BLACK, align=PP_ALIGN.LEFT,
                font_name="Calibri"):
    txBox = slide.shapes.add_textbox(Inches(left), Inches(top),
                                     Inches(width), Inches(height))
    tf = txBox.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size); p.font.bold = bold; p.font.italic = italic
    p.font.color.rgb = color; p.font.name = font_name; p.alignment = align
    return txBox

def add_section_title(slide, left, top, width, text):
    return add_textbox(slide, left, top, width, 0.2, text,
                       font_size=9, bold=True, italic=True, color=PP_GREEN_DARK)

def make_pie_chart(labels, sizes, colors, figsize=(1.8, 1.8)):
    fig, ax = plt.subplots(figsize=figsize)
    wedges, texts, autotexts = ax.pie(
        sizes, labels=None, colors=colors, autopct='%1.0f%%',
        startangle=90, textprops={'fontsize': 7, 'fontfamily': 'sans-serif'}
    )
    for t in autotexts:
        t.set_color('white'); t.set_fontweight('bold')
    ax.legend(labels, loc='center left', bbox_to_anchor=(1, 0.5),
              fontsize=6, frameon=False)
    plt.tight_layout()
    buf = BytesIO()
    fig.savefig(buf, format='png', dpi=200, bbox_inches='tight',
                transparent=True, pad_inches=0.05)
    buf.seek(0); plt.close(fig)
    return buf

def make_bar_chart(labels, values, title="", ylabel="", figsize=(5.5, 2.0),
                   cagr_text=None, colors=None, annotations=None):
    fig, ax = plt.subplots(figsize=figsize)
    bar_colors = colors or [MPL[0]] * len(values)
    bars = ax.bar(labels, values, color=bar_colors, width=0.55, edgecolor='none')

    for bar, val in zip(bars, values):
        ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + max(values) * 0.02,
                f'{val:,.1f}', ha='center', va='bottom', fontsize=7,
                fontweight='bold', fontfamily='sans-serif')

    ax.set_ylabel(ylabel, fontsize=7, fontfamily='sans-serif')
    ax.tick_params(axis='both', labelsize=7)
    ax.spines['top'].set_visible(False)
    ax.spines['right'].set_visible(False)
    ax.spines['left'].set_color('#CCCCCC')
    ax.spines['bottom'].set_color('#CCCCCC')

    if cagr_text:
        ax.text(0.98, 0.95, cagr_text, transform=ax.transAxes, fontsize=7,
                ha='right', va='top', fontfamily='sans-serif',
                bbox=dict(boxstyle='round,pad=0.3', facecolor='#E8F5E9',
                          edgecolor='none'))

    if annotations:
        for ann in annotations:
            ax.annotate(ann['text'],
                        xy=(ann['x'], ann['y']),
                        xytext=(ann['xt'], ann['yt']),
                        fontsize=6, fontfamily='sans-serif', color='#00583D',
                        arrowprops=dict(arrowstyle='->', color='#00583D', lw=0.8),
                        ha='center', va='bottom',
                        bbox=dict(boxstyle='round,pad=0.2', facecolor='#E8F5E9',
                                  edgecolor='#00583D', linewidth=0.5))

    plt.tight_layout()
    buf = BytesIO()
    fig.savefig(buf, format='png', dpi=200, bbox_inches='tight',
                transparent=True, pad_inches=0.05)
    buf.seek(0); plt.close(fig)
    return buf


def build_pptx():
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank

    # ─── HEADER BAR ──────────────────────────────────────────
    add_rect(slide, 0, 0, SLIDE_W.inches, HEADER_H, PP_GREEN_DARK)
    add_textbox(slide, MARGIN + 0.05, 0.1, 9, 0.4,
                "Milleis Banque (Group) at a glance",
                font_size=20, bold=True, color=PP_WHITE)
    add_textbox(slide, SLIDE_W.inches - 3.2, 0.08, 3, 0.4,
                "MILLEIS", font_size=14, bold=True, color=PP_WHITE,
                align=PP_ALIGN.RIGHT)

    # ─── LEFT COLUMN: MANAGEMENT ─────────────────────────────
    y = CONTENT_T
    add_section_title(slide, LEFT_X, y, LEFT_W, "Key management")
    y += 0.22

    mgmt = [
        ("Nicolas Hubert", "Directeur Général (CEO)"),
        ("Julien Calvar", "Dir. Général Délégué (Deputy CEO)"),
        ("Chantal Lory", "Chairwoman of the Board"),
    ]
    for name, title in mgmt:
        add_rect(slide, LEFT_X, y, 0.35, 0.35, PP_GREEN_BG)
        add_textbox(slide, LEFT_X + 0.42, y - 0.02, LEFT_W - 0.45, 0.18,
                    name, font_size=7.5, bold=True, color=PP_BLACK)
        add_textbox(slide, LEFT_X + 0.42, y + 0.13, LEFT_W - 0.45, 0.18,
                    title, font_size=6.5, italic=True, color=PP_GRAY)
        y += 0.42

    # ─── LEFT COLUMN: KEY METRICS ────────────────────────────
    y += 0.08
    add_section_title(slide, LEFT_X, y, LEFT_W, "Key info and KPIs(1)")
    y += 0.22

    kpis = [
        ("€12.6bn", "Assets under management"),
        ("€150m", "NBI (2024)"),
        ("17.8%", "CET1 ratio"),
        ("~700", "Employees"),
        ("~64,000", "Client families"),
    ]
    for value, label in kpis:
        add_textbox(slide, LEFT_X, y, LEFT_W, 0.18,
                    value, font_size=12, bold=True, color=PP_GREEN_DARK)
        add_textbox(slide, LEFT_X, y + 0.17, LEFT_W, 0.13,
                    label, font_size=6.5, color=PP_GRAY)
        y += 0.35

    # ─── LEFT COLUMN: SHAREHOLDING ───────────────────────────
    y += 0.06
    add_section_title(slide, LEFT_X, y, LEFT_W, "Shareholding structure(2)")
    y += 0.22

    sh_labels = ["AnaCap Financial\nPartners", "CDO founding\nfamilies",
                 "Management &\nemployees"]
    sh_sizes = [80, 15, 5]
    sh_colors = [MPL[0], MPL[2], MPL[4]]
    pie_buf = make_pie_chart(sh_labels, sh_sizes, sh_colors, figsize=(2.2, 1.2))
    slide.shapes.add_picture(pie_buf, Inches(LEFT_X), Inches(y),
                             Inches(LEFT_W), Inches(1.1))

    # ─── CENTER COLUMN: OVERVIEW ─────────────────────────────
    add_section_title(slide, CENTER_X, CONTENT_T, CENTER_W, "Business overview")

    txBox = slide.shapes.add_textbox(
        Inches(CENTER_X), Inches(CONTENT_T + 0.22),
        Inches(CENTER_W), Inches(ZOOM_T - CONTENT_T - 0.35)
    )
    tf = txBox.text_frame
    tf.word_wrap = True
    tf.auto_size = None

    bullets = [
        ("Founded in 1917 as Barclays France,",
         "Milleis Banque Privée is a leading French independent private bank headquartered in Paris (2 Avenue Hoche), serving ~64,000 affluent and HNW families through 19 branches nationwide"),
        ("Acquired by AnaCap Financial Partners in 2017,",
         "the bank underwent a strategic transformation — rebranding to Milleis, migrating IT systems, and building an open-architecture product offering across wealth management, insurance, and credit"),
        ("Merger with Cholet Dupont Oudart (Feb 2023)",
         "combined two complementary platforms, creating France's 3rd largest independent wealth manager with €12.5bn AuM and ~70,000 clients"),
        ("NBI reached €150m in 2024,",
         "reflecting a turnaround to operational profitability (normalized PBT €17m in 2023) supported by 16% annual AuM growth and strong new money inflows (+25% p.a.) over 2019-2022"),
        ("LCL and Crédit Agricole Assurances entered exclusive acquisition talks (Jul 2025)",
         "with AnaCap; LCL to acquire Milleis Banque and CDO, while CAA acquires Milleis Vie — expected closing H1 2026"),
    ]

    for i, (bold_part, rest) in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_before = Pt(3); p.space_after = Pt(2); p.level = 0

        run_b = p.add_run()
        run_b.text = "■ "; run_b.font.size = Pt(5)
        run_b.font.color.rgb = PP_GREEN_DARK; run_b.font.name = "Calibri"

        run_bold = p.add_run()
        run_bold.text = bold_part + " "; run_bold.font.size = Pt(7)
        run_bold.font.bold = True; run_bold.font.name = "Calibri"
        run_bold.font.color.rgb = PP_BLACK

        run_text = p.add_run()
        run_text.text = rest; run_text.font.size = Pt(7)
        run_text.font.name = "Calibri"; run_text.font.color.rgb = PP_BLACK

    # ─── RIGHT COLUMN: FINANCIAL TABLE ───────────────────────
    add_section_title(slide, RIGHT_X, CONTENT_T, RIGHT_W,
                      "Milleis — Key financials")

    FIN_HEADER = ["In €m — FYE 31/12", "2021a", "2022a", "2023a", "2024a",
                  "'21-'24\nCAGR"]
    FIN_ROWS = [
        # (metric, [y1,y2,y3,y4,cagr], section_or_None, is_bold)
        ("Income statement", [], "section", False),
        ("NII (statutory)",    ["13", "14", "12", "n.a.", "n.m."], None, False),
        ("NBI (Group)(3)",     ["n.a.", "n.a.", "150", "150", "n.m."], None, False),
        ("Net result (stat.)", ["(71)", "~0", "(101)", "n.a.", "n.m."], None, True),
        ("Balance sheet & AuM", [], "section", False),
        ("AuM (€bn)(4)",      ["~8", "~9", "12.5", "12.6", "~16%"], None, False),
        ("Total assets",       ["2,386", "2,302", "2,287", "n.a.", ""], None, False),
        ("Customer deposits",  ["2,260", "2,056", "1,896", "n.a.", ""], None, False),
        ("Equity (Group)",     ["n.a.", "n.a.", "217", "n.a.", ""], None, False),
        ("Regulatory KPIs", [], "section", False),
        ("CET1 ratio(5)",     ["n.a.", "n.a.", "16.8%", "17.8%", "+1.0pp"], None, False),
        ("Leverage ratio(5)",  ["n.a.", "n.a.", "5.6%", "5.8%", "+0.2pp"], None, False),
        ("LCR(5)",             ["n.a.", "n.a.", "170%", "239%", "+69pp"], None, False),
    ]

    n_cols = len(FIN_HEADER)
    n_rows = len(FIN_ROWS) + 1
    table_h = 3.1
    FSZ = 7

    table_shape = slide.shapes.add_table(
        n_rows, n_cols,
        Inches(RIGHT_X), Inches(CONTENT_T + 0.22),
        Inches(RIGHT_W), Inches(table_h)
    )
    table = table_shape.table

    # Disable default styling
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

    CELL_PAD_V = Emu(3200)
    CELL_PAD_H = Emu(18000)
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
    for c, text in enumerate(FIN_HEADER):
        cell = table.cell(0, c)
        cell.fill.solid()
        cell.fill.fore_color.rgb = PP_GREEN_DARK if c < n_cols - 1 else PP_GREEN_MID
        _fmt_text(cell, text, sz=FSZ, bold=True, color=PP_WHITE,
                  align=PP_ALIGN.RIGHT if c > 0 else PP_ALIGN.LEFT)
        _add_border(cell, 'lnB', '00583D', 12700)

    # Data rows
    for r_idx, (metric, values, section, is_bold) in enumerate(FIN_ROWS):
        idx = r_idx + 1
        c0 = table.cell(idx, 0)

        if section == "section":
            _fmt_text(c0, metric, sz=FSZ, bold=True, italic=True, color=PP_GREEN_MID)
            for ci in range(n_cols):
                _add_border(table.cell(idx, ci), 'lnB', 'CCCCCC', 6350)
        elif is_bold:
            _fmt_text(c0, metric, sz=FSZ, bold=True, color=PP_BLACK)
            for ci in range(n_cols):
                _add_border(table.cell(idx, ci), 'lnT', 'AAAAAA', 6350)
                _add_border(table.cell(idx, ci), 'lnB', 'AAAAAA', 6350)
        else:
            _fmt_text(c0, metric, sz=FSZ, color=PP_BLACK)
            for ci in range(n_cols):
                _add_border(table.cell(idx, ci), 'lnB', 'E0E0E0', 3175)

        for c_idx, val in enumerate(values):
            cell = table.cell(idx, c_idx + 1)
            if val in ("n.a.", "n.m."):
                _fmt_text(cell, val, sz=FSZ, italic=True, color=PP_LGRAY,
                          align=PP_ALIGN.RIGHT)
            else:
                _fmt_text(cell, str(val), sz=FSZ, bold=is_bold,
                          color=PP_BLACK, align=PP_ALIGN.RIGHT)
            # CAGR column green tint
            if c_idx == len(values) - 1 and val and val not in ("", "n.m.", "n.a."):
                cell.fill.solid()
                cell.fill.fore_color.rgb = PP_GREEN_BG

    # ─── SEPARATOR LINE ─────────────────────────────────────
    line = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(MARGIN), Inches(ZOOM_T - 0.06),
        Inches(SLIDE_W.inches - 2 * MARGIN), Inches(0.01)
    )
    line.fill.solid(); line.fill.fore_color.rgb = PP_LGRAY
    line.line.fill.background()

    # ─── ZOOM 1: AuM Evolution ──────────────────────────────
    add_section_title(slide, ZOOM1_X, ZOOM_T, ZOOM1_W, "AuM evolution (€bn)")

    aum_labels = ['2020', '2021', '2022', '2023', '2024']
    aum_values = [7.0, 8.0, 9.0, 12.5, 12.6]
    aum_colors = [MPL[0], MPL[0], MPL[0], MPL[1], MPL[1]]

    bar_buf = make_bar_chart(
        aum_labels, aum_values,
        ylabel="€bn", figsize=(5.5, 2.0),
        cagr_text="CAGR '20-'24: ~16%",
        colors=aum_colors,
        annotations=[
            {'text': 'CDO merger\n(+€4bn)', 'x': 3, 'y': 12.5,
             'xt': 2.3, 'yt': 13.5},
        ]
    )
    slide.shapes.add_picture(bar_buf,
        Inches(ZOOM1_X), Inches(ZOOM_T + 0.25),
        Inches(ZOOM1_W), Inches(ZOOM_H - 0.35))

    # ─── ZOOM 2: Company Timeline ───────────────────────────
    add_section_title(slide, ZOOM2_X, ZOOM_T, ZOOM2_W, "Company timeline")

    tl_y = ZOOM_T + 1.0
    # Main timeline line
    add_rect(slide, ZOOM2_X + 0.15, tl_y, ZOOM2_W - 0.3, 0.02, PP_GREEN_DARK)

    events = [
        ("1917", "Barclays opens\nbranch in France", True),
        ("1992", "Acquires\nEuropéenne\nde Banque", False),
        ("2005", "Acquires ING\nFerri & ING PB", True),
        ("2017", "AnaCap\nacquires\nBarclays France", False),
        ("2018", "Rebrands to\nMilleis Banque", True),
        ("2023", "Merges with\nCholet Dupont\nOudart", False),
        ("2025", "LCL / CA\nacquisition\nnegotiations", True),
    ]
    ev_spacing = (ZOOM2_W - 0.5) / (len(events) - 1)

    for i, (year, desc, above) in enumerate(events):
        ex = ZOOM2_X + 0.25 + i * ev_spacing
        # Dot
        add_rect(slide, ex - 0.04, tl_y - 0.04, 0.08, 0.08, PP_GREEN_DARK)
        # Year label
        add_textbox(slide, ex - 0.4, tl_y - 0.22, 0.8, 0.15,
                    year, font_size=7, bold=True, color=PP_GREEN_DARK,
                    align=PP_ALIGN.CENTER)
        # Description (alternate above/below)
        if above:
            desc_y = tl_y + 0.12
        else:
            desc_y = tl_y - 0.72
        add_textbox(slide, ex - 0.55, desc_y, 1.1, 0.5,
                    desc, font_size=5.5, color=PP_GRAY, align=PP_ALIGN.CENTER)

    # ─── NOTES ───────────────────────────────────────────────
    notes = ("Notes: (1) As of FY24. (2) Estimated; exact stakes undisclosed. "
             "(3) Group consolidated NBI; pre-merger data n.a. "
             "(4) 2020-2022 = Milleis standalone (est.); 2023+ incl. CDO (~€4bn). "
             "(5) CFHM Milleis consolidated (Pillar 3). "
             "Sources: Pappers, Pillar 3 reports, DPEF 2023, company information, press releases.")
    add_textbox(slide, MARGIN, NOTES_T, SLIDE_W.inches - 2 * MARGIN, 0.2,
                notes, font_size=5.5, color=PP_GRAY)

    # ─── FOOTER BAR ──────────────────────────────────────────
    add_rect(slide, 0, FOOTER_T, SLIDE_W.inches, FOOTER_H, PP_GREEN_DARK)
    tb_l = slide.shapes.add_textbox(Inches(MARGIN + 0.05), Inches(FOOTER_T + 0.06),
                                    Inches(5), Inches(0.22))
    tf_l = tb_l.text_frame; tf_l.word_wrap = False
    p_l = tf_l.paragraphs[0]
    r_bnp = p_l.add_run(); r_bnp.text = "BNP PARIBAS"
    r_bnp.font.size = Pt(8); r_bnp.font.bold = True
    r_bnp.font.color.rgb = PP_WHITE; r_bnp.font.name = "Calibri"
    r_tag = p_l.add_run(); r_tag.text = "    The bank for a changing world"
    r_tag.font.size = Pt(6.5); r_tag.font.color.rgb = RGBColor(0xCC, 0xCC, 0xCC)
    r_tag.font.name = "Calibri"

    add_textbox(slide, SLIDE_W.inches - 5, FOOTER_T + 0.06, 4.7, 0.22,
                "Company profile   |   Milleis Banque   |   April 2026   |   1",
                font_size=6.5, color=RGBColor(0xCC, 0xCC, 0xCC),
                align=PP_ALIGN.RIGHT)

    return prs


# ══════════════════════════════════════════════════════════════
# PPTX CLEANUP
# ══════════════════════════════════════════════════════════════
def clean_pptx(filepath):
    tmp = filepath + '.tmp'
    with zipfile.ZipFile(filepath, 'r') as zin:
        with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if 'printerSettings' in item.filename:
                    continue
                data = zin.read(item.filename)
                if item.filename == 'ppt/_rels/presentation.xml.rels':
                    data = re.sub(rb'<Relationship[^>]*printerSettings[^>]*/>', b'', data)
                if item.filename == '[Content_Types].xml':
                    data = re.sub(rb'<Default Extension="bin"[^>]*/>', b'', data)
                zout.writestr(item, data)
    shutil.move(tmp, filepath)


# ══════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════
if __name__ == "__main__":
    # Excel
    xl_path = os.path.join(OUTPUT_DIR, "milleis-audit.xlsx")
    wb = build_excel()
    wb.save(xl_path)
    print(f"Excel audit trail saved to: {xl_path}")

    # PowerPoint
    pptx_path = os.path.join(OUTPUT_DIR, "milleis-profile.pptx")
    prs = build_pptx()
    prs.save(pptx_path)
    clean_pptx(pptx_path)
    print(f"PowerPoint profile saved to: {pptx_path}")
