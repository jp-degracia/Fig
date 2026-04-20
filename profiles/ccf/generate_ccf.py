#!/usr/bin/env python3
"""CCF Group — Profile Generation Script
Generates: Excel audit trail + PowerPoint 1-pager slide
"""

import os, sys
from io import BytesIO
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from lxml.etree import SubElement
from copy import deepcopy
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
XL_GREEN_DARK  = "00583D"
XL_GREEN_MID   = "00915A"
XL_GREEN_BG    = "E8F5E9"
XL_WHITE       = "FFFFFF"
XL_GRAY        = "F5F5F5"
XL_RED         = "C0392B"
XL_BLUE        = "0563C1"
XL_BLACK       = "1A1A1A"

# RGB for python-pptx (BNP Paribas palette)
PP_GREEN_DARK  = RGBColor(0x00, 0x58, 0x3D)
PP_GREEN_MID   = RGBColor(0x00, 0x91, 0x5A)
PP_GREEN_ACC   = RGBColor(0x40, 0x91, 0x6C)
PP_GREEN_BG    = RGBColor(0xE8, 0xF5, 0xE9)
PP_WHITE       = RGBColor(0xFF, 0xFF, 0xFF)
PP_BLACK       = RGBColor(0x1A, 0x1A, 0x1A)
PP_GRAY        = RGBColor(0x66, 0x66, 0x66)
PP_LGRAY       = RGBColor(0xBB, 0xBB, 0xBB)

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
CAGR_FILL = PatternFill(start_color=XL_GREEN_BG, end_color=XL_GREEN_BG, fill_type="solid")
THIN_B   = Border(bottom=Side(style="thin", color="CCCCCC"))
SUB_B    = Border(top=Side(style="thin", color=XL_BLACK), bottom=Side(style="thin", color="CCCCCC"))
HDR_B    = Border(bottom=Side(style="medium", color=XL_GREEN_DARK))
C_ALIGN  = Alignment(horizontal="center", vertical="center")
R_ALIGN  = Alignment(horizontal="right", vertical="center")
L_ALIGN  = Alignment(horizontal="left", vertical="center")

def col(n): return get_column_letter(n)

# ══════════════════════════════════════════════════════════════
# EXCEL GENERATION
# ══════════════════════════════════════════════════════════════
def build_excel():
    wb = Workbook()
    ws = wb.active
    ws.title = "Financials"
    ws.sheet_properties.tabColor = XL_GREEN_DARK

    YEARS = ["2021a", "2022a", "2023a", "2024a"]
    headers = ["Metric", "Source"] + YEARS + ["CAGR"]
    NC = len(headers)  # 7
    FC = 3  # first data col (C)
    LC = 6  # last data col (F)
    CC = 7  # CAGR col (G)

    # Title
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=NC)
    c = ws.cell(1, 1, "CCF Group — Financial Audit Trail (€m, FYE 31/12)")
    c.font = Font(name="Calibri", size=12, bold=True, color=XL_GREEN_DARK)

    # Headers
    for i, h in enumerate(headers, 1):
        c = ws.cell(2, i, h)
        c.font = H_FONT; c.fill = H_FILL; c.border = HDR_B
        c.alignment = C_ALIGN if i > 2 else L_ALIGN

    r = 3  # current row

    def section(label):
        nonlocal r
        c = ws.cell(r, 1, label); c.font = S_FONT
        for j in range(1, NC+1):
            ws.cell(r, j).border = Border(bottom=Side(style="dotted", color="CCCCCC"))
        r += 1

    def data_row(name, vals, src, bold=False, subtotal=False, fmt='#,##0'):
        nonlocal r
        ws.cell(r, 1, name).font = B_FONT if bold or subtotal else D_FONT
        ws.cell(r, 1).alignment = L_ALIGN
        ws.cell(r, 2, src).font = SRC_FONT
        for i, v in enumerate(vals):
            c = ws.cell(r, FC+i)
            c.value = v; c.alignment = R_ALIGN; c.number_format = fmt
            if isinstance(v, (int, float)) and v < 0:
                c.font = Font(name="Calibri", size=9, bold=bold, color=XL_RED)
            else:
                c.font = B_FONT if bold else D_FONT
        brd = SUB_B if subtotal else THIN_B
        for j in range(1, NC+1):
            ws.cell(r, j).border = brd
        return r

    def cagr_nm():
        """CAGR = n.m. (scope change)"""
        nonlocal r
        c = ws.cell(r, CC, "n.m.")
        c.font = Font(name="Calibri", size=9, italic=True, color="888888")
        c.fill = CAGR_FILL; c.alignment = R_ALIGN

    def formula_row(name, formula_tpl, src, bold=False, subtotal=False, fmt='#,##0'):
        """Row with Excel formulas across year columns."""
        nonlocal r
        ws.cell(r, 1, name).font = B_FONT if bold or subtotal else D_FONT
        ws.cell(r, 1).alignment = L_ALIGN
        ws.cell(r, 2, src).font = SRC_FONT
        for i in range(4):
            c_letter = col(FC+i)
            formula = formula_tpl.replace("{c}", c_letter)
            c = ws.cell(r, FC+i)
            c.value = formula; c.alignment = R_ALIGN; c.number_format = fmt
            c.font = B_FONT if bold else D_FONT
        brd = SUB_B if subtotal else THIN_B
        for j in range(1, NC+1):
            ws.cell(r, j).border = brd
        return r

    # ── P&L ──
    section("P&L")

    data_row("Net interest income", [156, 173, 157, 515], "IP FY24 p.28"); cagr_nm(); nii = r; r += 1
    data_row("Net fee & commission income", [17, 24, 18, 202], "IP FY24 p.28"); cagr_nm(); nfci = r; r += 1
    data_row("Other income", [17, 87, 30, 92], "IP FY24 p.28"); cagr_nm(); oi = r; r += 1
    formula_row("Net banking income", f"={col(FC)}{{c_off}}{nii}+{{c}}{nfci}+{{c}}{oi}".replace("{c_off}",""),
                "Sum", bold=True, subtotal=True)
    # Fix: need proper formula
    ws.cell(r, 1, "Net banking income").font = B_FONT
    ws.cell(r, 2, "Sum").font = SRC_FONT
    for i in range(4):
        c_l = col(FC+i)
        ws.cell(r, FC+i).value = f"={c_l}{nii}+{c_l}{nfci}+{c_l}{oi}"
        ws.cell(r, FC+i).font = B_FONT; ws.cell(r, FC+i).alignment = R_ALIGN
        ws.cell(r, FC+i).number_format = '#,##0'
    for j in range(1, NC+1): ws.cell(r, j).border = SUB_B
    cagr_nm(); nbi = r; r += 1

    data_row("Operating expenses", [-183, -277, -305, -737], "IP FY24 p.28"); cagr_nm(); opex = r; r += 1
    data_row("Depreciation & amortisation", [-8, -12, -14, -189], "IP FY24 p.28"); cagr_nm(); da = r; r += 1
    data_row("  of which CDI amortisation", [0, 0, 0, -148], "IP FY24 p.28"); cagr_nm(); cdi = r; r += 1
    data_row("Cost of risk", [-2, -25, -56, -81], "IP FY24 p.28"); cagr_nm(); cor = r; r += 1

    # Operating income = NBI + OpEx + D&A + CoR
    ws.cell(r, 1, "Operating income").font = B_FONT
    ws.cell(r, 2, "Computed").font = SRC_FONT
    for i in range(4):
        c_l = col(FC+i)
        ws.cell(r, FC+i).value = f"={c_l}{nbi}+{c_l}{opex}+{c_l}{da}+{c_l}{cor}"
        ws.cell(r, FC+i).font = B_FONT; ws.cell(r, FC+i).alignment = R_ALIGN
        ws.cell(r, FC+i).number_format = '#,##0'
    for j in range(1, NC+1): ws.cell(r, j).border = THIN_B
    cagr_nm(); opi = r; r += 1

    data_row("Income from other assets", [1, 2, -1, 0], "IP FY24 p.28"); cagr_nm(); ioa = r; r += 1
    data_row("Acquisition gain", [0, 0, 0, 2466], "IP FY24 p.28"); cagr_nm(); acq = r; r += 1

    # PBT
    ws.cell(r, 1, "Profit before tax").font = B_FONT
    ws.cell(r, 2, "Computed").font = SRC_FONT
    for i in range(4):
        c_l = col(FC+i)
        ws.cell(r, FC+i).value = f"={c_l}{opi}+{c_l}{ioa}+{c_l}{acq}"
        ws.cell(r, FC+i).font = B_FONT; ws.cell(r, FC+i).alignment = R_ALIGN
        ws.cell(r, FC+i).number_format = '#,##0'
    for j in range(1, NC+1): ws.cell(r, j).border = SUB_B
    cagr_nm(); pbt = r; r += 1

    data_row("Tax", [-31, 21, 13, -15], "IP FY24 p.28"); cagr_nm(); tax = r; r += 1

    # Net income
    ws.cell(r, 1, "Net income").font = B_FONT
    ws.cell(r, 2, "Computed").font = SRC_FONT
    for i in range(4):
        c_l = col(FC+i)
        ws.cell(r, FC+i).value = f"={c_l}{pbt}+{c_l}{tax}"
        ws.cell(r, FC+i).font = B_FONT; ws.cell(r, FC+i).alignment = R_ALIGN
        ws.cell(r, FC+i).number_format = '#,##0'
    for j in range(1, NC+1): ws.cell(r, j).border = SUB_B
    cagr_nm(); ni = r; r += 1

    r += 1  # blank

    # ── ADJUSTMENTS ──
    section("Normalization adjustments")
    data_row("CCF Project costs", [14, 101, 122, 35], "IP FY24 p.28"); cagr_nm(); pc = r; r += 1
    data_row("Restructuring costs", [6, 0, 17, 60], "IP FY24 p.28"); cagr_nm(); rc = r; r += 1
    data_row("Exceptional swap (gains)/losses", [3, -72, -28, 0], "IP FY24 p.28"); cagr_nm(); sw = r; r += 1

    # PBT ex one-offs
    ws.cell(r, 1, "PBT (excl. one-offs)").font = B_FONT
    ws.cell(r, 2, "Computed").font = SRC_FONT
    for i in range(4):
        c_l = col(FC+i)
        ws.cell(r, FC+i).value = f"={c_l}{pbt}-{c_l}{acq}+{c_l}{pc}+{c_l}{rc}+{c_l}{sw}"
        ws.cell(r, FC+i).font = B_FONT; ws.cell(r, FC+i).alignment = R_ALIGN
        ws.cell(r, FC+i).number_format = '#,##0'
    for j in range(1, NC+1): ws.cell(r, j).border = SUB_B
    cagr_nm(); pbt_norm = r; r += 1

    # Capital generation
    ws.cell(r, 1, "Capital generation before tax").font = B_FONT
    ws.cell(r, 2, "Computed").font = SRC_FONT
    for i in range(4):
        c_l = col(FC+i)
        ws.cell(r, FC+i).value = f"={c_l}{pbt_norm}-{c_l}{cdi}"
        ws.cell(r, FC+i).font = B_FONT; ws.cell(r, FC+i).alignment = R_ALIGN
        ws.cell(r, FC+i).number_format = '#,##0'
    for j in range(1, NC+1): ws.cell(r, j).border = SUB_B
    cagr_nm(); r += 1

    r += 1  # blank

    # ── BALANCE SHEET ──
    section("Balance sheet")
    data_row("Cash and due from banks", [636, 463, 597, 4633], "IP FY24 p.29"); cagr_nm(); r += 1
    data_row("Financial assets", [262, 217, 304, 5431], "IP FY24 p.29"); cagr_nm(); r += 1
    data_row("Due from customers", [6639, 6938, 6678, 18261], "IP FY24 p.29"); cagr_nm(); loans = r; r += 1
    data_row("Intangible assets", [20, 27, 38, 1363], "IP FY24 p.29"); cagr_nm(); r += 1
    data_row("Other assets", [278, 722, 590, 1368], "IP FY24 p.29"); cagr_nm(); r += 1

    # Total assets
    ta_start = r - 5
    ws.cell(r, 1, "Total assets").font = B_FONT
    ws.cell(r, 2, "Sum").font = SRC_FONT
    for i in range(4):
        c_l = col(FC+i)
        ws.cell(r, FC+i).value = f"=SUM({c_l}{ta_start}:{c_l}{r-1})"
        ws.cell(r, FC+i).font = B_FONT; ws.cell(r, FC+i).alignment = R_ALIGN
        ws.cell(r, FC+i).number_format = '#,##0'
    for j in range(1, NC+1): ws.cell(r, j).border = SUB_B
    cagr_nm(); ta = r; r += 1

    r += 1
    data_row("Debt securities issued", [2161, 1721, 1803, 5325], "IP FY24 p.29"); cagr_nm(); r += 1
    data_row("Due to banks", [356, 391, 284, 38], "IP FY24 p.29"); cagr_nm(); r += 1
    data_row("Due to customers", [4079, 4479, 4536, 20941], "IP FY24 p.29"); cagr_nm(); dep = r; r += 1
    data_row("Other liabilities", [254, 599, 523, 1148], "IP FY24 p.29"); cagr_nm(); r += 1
    data_row("Subordinated debts", [100, 89, 93, 97], "IP FY24 p.29"); cagr_nm(); r += 1
    data_row("Shareholders' equity (incl. AT1)", [879, 1031, 931, 3498], "IP FY24 p.29", bold=True); cagr_nm(); eq = r; r += 1

    r += 1

    # ── KPIs ──
    section("KPIs")

    # CIR excl. CDI = -(OpEx + D&A - CDI) / NBI
    ws.cell(r, 1, "CIR (excl. CDI amortisation)").font = D_FONT
    ws.cell(r, 2, "Computed").font = SRC_FONT
    for i in range(4):
        c_l = col(FC+i)
        ws.cell(r, FC+i).value = f"=-({c_l}{opex}+{c_l}{da}-{c_l}{cdi})/{c_l}{nbi}"
        ws.cell(r, FC+i).alignment = R_ALIGN; ws.cell(r, FC+i).number_format = '0.0%'
        ws.cell(r, FC+i).font = D_FONT
    for j in range(1, NC+1): ws.cell(r, j).border = THIN_B
    c = ws.cell(r, CC, "n.m."); c.font = Font(name="Calibri", size=9, italic=True, color="888888"); c.fill = CAGR_FILL; c.alignment = R_ALIGN
    cir = r; r += 1

    # NIM
    data_row("Net interest margin", [0.024, 0.023, 0.021, 0.026], "IP FY24 p.28", fmt='0.0%')
    c = ws.cell(r, CC, "n.m."); c.font = Font(name="Calibri", size=9, italic=True, color="888888"); c.fill = CAGR_FILL; c.alignment = R_ALIGN
    r += 1

    # CoR bps
    data_row("Cost of risk (bps)", [3, 33, 74, 41], "IP FY24 p.28", fmt='0')
    c = ws.cell(r, CC, "n.m."); c.font = Font(name="Calibri", size=9, italic=True, color="888888"); c.fill = CAGR_FILL; c.alignment = R_ALIGN
    r += 1

    # NPL
    data_row("NPL ratio", [0.024, 0.045, 0.037, 0.037], "IP FY24 p.31", fmt='0.0%')
    c = ws.cell(r, CC, "n.m."); c.font = Font(name="Calibri", size=9, italic=True, color="888888"); c.fill = CAGR_FILL; c.alignment = R_ALIGN
    r += 1

    # CET1
    data_row("CET1 ratio", [None, None, None, 0.166], "IP FY24 p.40", fmt='0.0%')
    c = ws.cell(r, CC, "n.m."); c.font = Font(name="Calibri", size=9, italic=True, color="888888"); c.fill = CAGR_FILL; c.alignment = R_ALIGN
    r += 1

    # L/D
    ws.cell(r, 1, "Loan-to-deposit ratio").font = D_FONT
    ws.cell(r, 2, "Computed").font = SRC_FONT
    for i in range(4):
        c_l = col(FC+i)
        ws.cell(r, FC+i).value = f"={c_l}{loans}/{c_l}{dep}"
        ws.cell(r, FC+i).alignment = R_ALIGN; ws.cell(r, FC+i).number_format = '0%'
        ws.cell(r, FC+i).font = D_FONT
    for j in range(1, NC+1): ws.cell(r, j).border = THIN_B
    c = ws.cell(r, CC, "n.m."); c.font = Font(name="Calibri", size=9, italic=True, color="888888"); c.fill = CAGR_FILL; c.alignment = R_ALIGN
    r += 1

    # Column widths
    ws.column_dimensions['A'].width = 32
    ws.column_dimensions['B'].width = 18
    for i in range(FC, CC+1):
        ws.column_dimensions[col(i)].width = 14
    ws.freeze_panes = "C3"

    # ── SOURCES SHEET ──
    ws2 = wb.create_sheet("Sources")
    ws2.sheet_properties.tabColor = XL_GREEN_MID
    sh = ["#", "Source Name", "URL", "Local File", "Date Accessed", "Pages Used", "Notes"]
    for i, h in enumerate(sh, 1):
        c = ws2.cell(1, i, h); c.font = H_FONT; c.fill = H_FILL; c.border = HDR_B; c.alignment = L_ALIGN

    sources = [
        [1, "CCF Group Investor Presentation FY2024", "https://www.groupeccf.fr/sites/corporate/files/medias/documents/2025-02/CCF%20Group%20Investor%20Relations%20-%20FY%202024.pdf",
         "sources/ccf-investor-presentation-fy2024.pdf", "2026-04-17", "pp.4-42", "Primary source. Unaudited consolidated financials."],
        [2, "CCF Group Investor Presentation FY2023", "https://www.groupeccf.fr/sites/corporate/files/medias/documents/2024-02/CCF%20Group%20Investor%20Presentation%20FY%202023.pdf",
         "sources/ccf-investor-presentation-fy2023.pdf", "2026-04-17", "Full doc", "My Money Group standalone FY2023"],
        [3, "CCF Group IP H1 2025", "https://www.groupeccf.fr/sites/corporate/files/medias/documents/2025-09/CCF%20Group%20IP%20-%20H1%202025.pdf",
         "sources/ccf-investor-presentation-h1-2025.pdf", "2026-04-17", "Full doc", "Most recent update"],
        [4, "Moody's Credit Opinion Jan 2026", "https://www.groupeccf.fr/sites/corporate/files/medias/documents/2026-01/Moodys%20Credit%20Opinion%20January%202026.pdf",
         "sources/moodys-credit-opinion-jan2026.pdf", "2026-04-17", "Full doc", "Baa2 Stable"],
        [5, "CCF Group Governance page", "https://www.groupeccf.fr/en/our-gouvernance", "—", "2026-04-17", "Full page", "Board + Exec. Committee"],
        [6, "CCF Group website - About", "https://www.groupeccf.fr/en/about-us", "—", "2026-04-17", "Full page", "Background & history"],
    ]
    for i, row in enumerate(sources):
        for j, v in enumerate(row, 1):
            c = ws2.cell(i+2, j, v); c.font = D_FONT; c.border = THIN_B
        ws2.cell(i+2, 3).font = SRC_FONT

    for i, w in enumerate([5, 38, 55, 42, 14, 14, 45], 1):
        ws2.column_dimensions[col(i)].width = w

    path = os.path.join(OUTPUT_DIR, "ccf-audit.xlsx")
    wb.save(path)
    print(f"Excel saved: {path}")

# ══════════════════════════════════════════════════════════════
# CHART HELPERS
# ══════════════════════════════════════════════════════════════
def make_pie(labels, sizes, colors, title="", figsize=(2.5, 1.6)):
    fig, ax = plt.subplots(figsize=figsize)
    wedges, _, autotexts = ax.pie(sizes, labels=None, colors=colors,
        autopct='%1.0f%%', startangle=90, textprops={'fontsize': 7, 'family': 'sans-serif'})
    for t in autotexts: t.set_color('white'); t.set_fontweight('bold')
    ax.legend(labels, loc='center left', bbox_to_anchor=(1, 0.5), fontsize=6, frameon=False)
    if title: ax.set_title(title, fontsize=8, fontweight='bold', color='#00583D', pad=8)
    plt.tight_layout()
    buf = BytesIO()
    fig.savefig(buf, format='png', dpi=200, bbox_inches='tight', transparent=True, pad_inches=0.02)
    buf.seek(0); plt.close(fig); return buf

def make_timeline(events, figsize=(6.2, 2.0)):
    fig, ax = plt.subplots(figsize=figsize)
    ax.set_xlim(-0.5, len(events)-0.5)
    ax.set_ylim(-1.5, 1.5)
    ax.axhline(0, color='#00583D', linewidth=2, zorder=1)
    for i, (yr, txt) in enumerate(events):
        ax.plot(i, 0, 'o', color='#00583D', markersize=8, zorder=3,
                markeredgecolor='white', markeredgewidth=1.5)
        ax.text(i, 0.3, yr, ha='center', va='bottom', fontsize=8, fontweight='bold',
                color='#00583D', family='sans-serif')
        y_off = -0.4 if i % 2 == 0 else 0.7
        va = 'top' if i % 2 == 0 else 'bottom'
        ax.text(i, y_off, txt, ha='center', va=va, fontsize=6.5, color='#555555',
                family='sans-serif', linespacing=1.3,
                bbox=dict(boxstyle='round,pad=0.3', facecolor='#E8F5E9', edgecolor='none'))
    ax.axis('off')
    plt.tight_layout()
    buf = BytesIO()
    fig.savefig(buf, format='png', dpi=200, bbox_inches='tight', transparent=True, pad_inches=0.02)
    buf.seek(0); plt.close(fig); return buf

# ══════════════════════════════════════════════════════════════
# PPTX TABLE BORDER HELPERS
# ══════════════════════════════════════════════════════════════
def _ensure_tcPr(cell):
    from lxml import etree
    tc = cell._tc
    tcPr = tc.find(qn('a:tcPr'))
    if tcPr is None:
        tcPr = etree.SubElement(tc, qn('a:tcPr'))
    return tcPr

def _clear_borders(cell):
    from lxml import etree
    tcPr = _ensure_tcPr(cell)
    for side in ('lnL', 'lnR', 'lnT', 'lnB'):
        el = tcPr.find(qn(f'a:{side}'))
        if el is not None:
            tcPr.remove(el)
        ln = etree.SubElement(tcPr, qn(f'a:{side}'))
        etree.SubElement(ln, qn('a:noFill'))

def _add_border(cell, side, hex_color, width=6350):
    from lxml import etree
    tcPr = _ensure_tcPr(cell)
    el = tcPr.find(qn(f'a:{side}'))
    if el is not None:
        tcPr.remove(el)
    ln = etree.SubElement(tcPr, qn(f'a:{side}'))
    ln.set('w', str(width))
    sf = etree.SubElement(ln, qn('a:solidFill'))
    sc = etree.SubElement(sf, qn('a:srgbClr'))
    sc.set('val', hex_color)

def _fmt_text(cell, text, sz=6, bold=False, italic=False, color=PP_BLACK, align=PP_ALIGN.LEFT):
    cell.text = text
    for p in cell.text_frame.paragraphs:
        p.font.size = Pt(sz); p.font.bold = bold; p.font.italic = italic
        p.font.color.rgb = color; p.font.name = "Calibri"; p.alignment = align
        p.space_before = Pt(0); p.space_after = Pt(0)

# ══════════════════════════════════════════════════════════════
# PPTX SHAPE HELPERS
# ══════════════════════════════════════════════════════════════
def add_rect(slide, l, t, w, h, color):
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(l), Inches(t), Inches(w), Inches(h))
    s.fill.solid(); s.fill.fore_color.rgb = color; s.line.fill.background()
    return s

def add_tb(slide, l, t, w, h, text="", sz=9, bold=False, italic=False, color=PP_BLACK, align=PP_ALIGN.LEFT):
    tb = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = tb.text_frame; tf.word_wrap = True; tf.auto_size = None
    p = tf.paragraphs[0]; p.text = text
    p.font.size = Pt(sz); p.font.bold = bold; p.font.italic = italic
    p.font.color.rgb = color; p.font.name = "Calibri"; p.alignment = align
    return tb

# ══════════════════════════════════════════════════════════════
# PPTX GENERATION
# ══════════════════════════════════════════════════════════════
def build_pptx():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    SW = 13.333; SH = 7.5; M = 0.25
    HH = 0.55; FH = 0.35
    CT = 0.7
    LX, LW = M, 1.85
    CX, CW = LX+LW+0.15, 4.0
    RX = CX+CW+0.15; RW = SW-RX-M
    ZT = 4.55; ZB = 6.85; ZH = ZB-ZT
    Z1X, Z1W = M, (SW-2*M-0.2)/2
    Z2X, Z2W = Z1X+Z1W+0.2, Z1W
    NT = ZB+0.05; FT = SH-FH

    # ── HEADER ──
    add_rect(slide, 0, 0, SW, HH, PP_GREEN_DARK)
    add_tb(slide, M+0.05, 0.08, 9, 0.4, "CCF Group at a glance", sz=20, bold=True, color=PP_WHITE)
    add_tb(slide, SW-3, 0.08, 2.7, 0.4, "CCF", sz=18, bold=True, color=PP_WHITE, align=PP_ALIGN.RIGHT)

    # ── LEFT COL: MANAGEMENT ──
    y = CT
    add_tb(slide, LX, y, LW, 0.2, "Key management", sz=9, bold=True, italic=True, color=PP_GREEN_DARK)
    y += 0.22
    mgmt = [("Niccolò Ubertalli", "CEO"), ("Jérôme Walter", "CFO"), ("Chad Leat", "Chairman of the Board")]
    for name, title in mgmt:
        add_rect(slide, LX, y, 0.35, 0.35, PP_GREEN_BG)
        add_tb(slide, LX+0.42, y-0.02, LW-0.45, 0.18, name, sz=7.5, bold=True)
        add_tb(slide, LX+0.42, y+0.13, LW-0.45, 0.18, title, sz=6.5, italic=True, color=PP_GRAY)
        y += 0.42

    # ── LEFT COL: KEY METRICS ──
    y += 0.06
    add_tb(slide, LX, y, LW, 0.2, "Key info and KPIs(1)", sz=9, bold=True, italic=True, color=PP_GREEN_DARK)
    y += 0.22
    metrics = [("€31bn", "Total assets"), ("818k", "Customers"), ("16.6%", "CET1 ratio"),
               ("~235", "Branches"), ("€26.5bn", "AuM (Wealth & Insurance)")]
    for val, lab in metrics:
        add_tb(slide, LX, y, LW, 0.18, val, sz=12, bold=True, color=PP_GREEN_DARK)
        add_tb(slide, LX, y+0.17, LW, 0.13, lab, sz=6.5, color=PP_GRAY)
        y += 0.34

    # ── LEFT COL: SHAREHOLDING ──
    y += 0.04
    add_tb(slide, LX, y, LW, 0.2, "Shareholding", sz=9, bold=True, italic=True, color=PP_GREEN_DARK)
    y += 0.2
    add_tb(slide, LX, y, LW, 0.4, "100% owned by funds\nmanaged by Cerberus\nCapital Management, LP",
           sz=7, color=PP_GRAY)

    # ── CENTER COL: OVERVIEW ──
    add_tb(slide, CX, CT, CW, 0.2, "Company overview", sz=9, bold=True, italic=True, color=PP_GREEN_DARK)
    tb = slide.shapes.add_textbox(Inches(CX), Inches(CT+0.22), Inches(CW), Inches(ZT-CT-0.3))
    tf = tb.text_frame; tf.word_wrap = True; tf.auto_size = None

    bullets = [
        ("Founded in 1917,", " CCF is a historic French banking brand with a premium positioning in affluent urban centres. Acquired by HSBC in 2000, it returned to independence on 1 January 2024 following the acquisition of HSBC France's retail banking operations by My Money Group (Cerberus)"),
        ("Diversified banking group", " organized around two pillars: CCF (retail banking & wealth management, €25bn assets, 718k customers) and My Money Bank (specialty finance — mortgage refinancing, auto & consumer, professional mortgages — €6bn assets, 100k customers)"),
        ("Premium client base:", " 60% high-end clients representing 77% of revenues. Open-architecture wealth management platform distributing products from Pictet, Goldman Sachs, Morgan Stanley and others. €26.5bn AuM with positive net flows since April 2024 (+€1.4bn vs. 2023)"),
        ("Deep transformation initiated", " in December 2024: branch consolidation (235→140-160), headcount optimization (~4,000→~2,500), ~€200m run-rate OpEx savings targeted. Ambition: \"la banque patrimoniale à taille humaine\", <60% CIR and >10% ROE by 2027"),
        ("Strong capital & liquidity:", " 16.6% CET1, 19.7% total capital ratio, €9bn liquidity capacity (477% LCR). Rated BBB-/Stable (S&P) and Baa2/Stable (Moody's). Now under direct ECB supervision since January 2025"),
    ]
    for i, (bold_part, rest) in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_before = Pt(3); p.space_after = Pt(2)
        rb = p.add_run(); rb.text = "■ "; rb.font.size = Pt(5); rb.font.color.rgb = PP_GREEN_DARK; rb.font.name = "Calibri"
        r1 = p.add_run(); r1.text = bold_part; r1.font.size = Pt(7); r1.font.bold = True; r1.font.name = "Calibri"; r1.font.color.rgb = PP_BLACK
        r2 = p.add_run(); r2.text = rest; r2.font.size = Pt(7); r2.font.name = "Calibri"; r2.font.color.rgb = PP_BLACK

    # ══════════════════════════════════════════════════════════
    # RIGHT COL: FINANCIALS TABLE (compact, clean borders)
    # ══════════════════════════════════════════════════════════
    add_tb(slide, RX, CT, RW, 0.2, "CCF Group — Key financials", sz=9, bold=True, italic=True, color=PP_GREEN_DARK)

    th = ["In €m — FYE 31/12", "2021a(3)", "2022a(3)", "2023a(3)", "2024a", "'21-'24\nCAGR"]
    rows = [
        ("P&L", [], "section"),
        ("Net interest income", ["156", "173", "157", "515", "n.m."], ""),
        ("Net fee & commission inc.", ["17", "24", "18", "202", "n.m."], ""),
        ("Other income", ["17", "87", "30", "92", "n.m."], ""),
        ("Net banking income", ["191", "284", "204", "809", "n.m."], "bold"),
        ("Operating expenses(1)", ["(191)", "(289)", "(319)", "(778)", "n.m."], ""),
        ("Cost of risk", ["(2)", "(25)", "(56)", "(81)", "n.m."], ""),
        ("PBT (normalized)(2)", ["22", "1", "(61)", "(104)", "n.m."], "bold"),
        ("Net income", ["(32)", "(7)", "(159)", "2,252", "n.m."], "bold"),
        ("Balance sheet", [], "section"),
        ("Total assets", ["7,835", "8,367", "8,206", "31,056", "n.m."], ""),
        ("Customer loans", ["6,639", "6,938", "6,678", "18,261", "n.m."], ""),
        ("Customer deposits", ["4,079", "4,479", "4,536", "20,941", "n.m."], ""),
        ("Shareholders' equity", ["879", "1,031", "931", "3,498", "n.m."], ""),
        ("KPIs", [], "section"),
        ("CIR (excl. CDI)(1)", ["100%", "102%", "156%", "96%", "n.m."], ""),
        ("NIM", ["2.4%", "2.3%", "2.1%", "2.6%", "n.m."], ""),
        ("Cost of risk (bps)", ["3", "33", "74", "41", "n.m."], ""),
        ("CET1 ratio", ["—", "—", "—", "16.6%", ""], ""),
        ("L/D ratio", ["163%", "155%", "147%", "87%", "n.m."], ""),
    ]
    nr = len(rows) + 1; nc = len(th)
    table_h = 3.1  # fixed height — must fit above zoom panels
    tshape = slide.shapes.add_table(nr, nc, Inches(RX), Inches(CT+0.22), Inches(RW), Inches(table_h))
    tbl = tshape.table

    # Disable all default table styling
    tblPr = tbl._tbl.tblPr
    for attr in ('firstRow', 'lastRow', 'firstCol', 'lastCol', 'bandRow', 'bandCol'):
        tblPr.set(attr, '0')
    for child in list(tblPr):
        if 'tblStyle' in child.tag:
            tblPr.remove(child)

    # Column widths
    label_w = 1.9
    data_w = (RW - label_w) / (nc - 1)
    tbl.columns[0].width = Inches(label_w)
    for i in range(1, nc):
        tbl.columns[i].width = Inches(data_w)

    # Clear ALL borders, set very tight margins — NO explicit row heights
    # (let the table shape height control row distribution)
    CELL_PAD_V = Emu(3200)   # ~0.0035" vertical padding
    CELL_PAD_H = Emu(18000)  # ~0.02" horizontal padding
    for ri in range(nr):
        for ci in range(nc):
            cell = tbl.cell(ri, ci)
            _clear_borders(cell)
            cell.margin_top = CELL_PAD_V
            cell.margin_bottom = CELL_PAD_V
            cell.margin_left = CELL_PAD_H
            cell.margin_right = CELL_PAD_H
            cell.fill.background()

    # Format header row
    FSZ = 7  # table font size
    for ci in range(nc):
        cell = tbl.cell(0, ci)
        cell.fill.solid()
        cell.fill.fore_color.rgb = PP_GREEN_DARK if ci < nc-1 else PP_GREEN_MID
        _fmt_text(cell, th[ci], sz=FSZ, bold=True, color=PP_WHITE,
                  align=PP_ALIGN.RIGHT if ci > 0 else PP_ALIGN.LEFT)
        _add_border(cell, 'lnB', '00583D', 12700)

    # Format data rows
    for ri, (label, vals, style) in enumerate(rows):
        idx = ri + 1
        c0 = tbl.cell(idx, 0)

        if style == "section":
            _fmt_text(c0, label, sz=FSZ, bold=True, italic=True, color=PP_GREEN_MID)
            for ci in range(nc):
                _add_border(tbl.cell(idx, ci), 'lnB', 'CCCCCC', 6350)
        elif style == "bold":
            _fmt_text(c0, label, sz=FSZ, bold=True, color=PP_BLACK)
            for ci in range(nc):
                _add_border(tbl.cell(idx, ci), 'lnT', 'AAAAAA', 6350)
                _add_border(tbl.cell(idx, ci), 'lnB', 'AAAAAA', 6350)
        else:
            _fmt_text(c0, label, sz=FSZ, color=PP_BLACK)
            for ci in range(nc):
                _add_border(tbl.cell(idx, ci), 'lnB', 'E0E0E0', 3175)

        for ci, v in enumerate(vals):
            cell = tbl.cell(idx, ci + 1)
            if v == "n.m.":
                _fmt_text(cell, "n.m.", sz=FSZ, italic=True, color=PP_LGRAY, align=PP_ALIGN.RIGHT)
            else:
                _fmt_text(cell, str(v), sz=FSZ, bold=(style == "bold"),
                          color=PP_BLACK, align=PP_ALIGN.RIGHT)
            # CAGR column green tint for real values
            if ci == len(vals) - 1 and v and v not in ("", "n.m."):
                cell.fill.solid()
                cell.fill.fore_color.rgb = PP_GREEN_BG

    # ── SEPARATOR ──
    add_rect(slide, M, ZT-0.06, SW-2*M, 0.01, PP_LGRAY)

    # ── ZOOM 1: TIMELINE ──
    add_tb(slide, Z1X, ZT, Z1W, 0.2, "Company history", sz=10, bold=True, color=PP_GREEN_DARK)
    events = [
        ("1917", "Creation of\nCCF"),
        ("1995", "GE acquires\nSOVAC"),
        ("2000", "HSBC acquires\nCCF"),
        ("2005", "CCF rebranded\nHSBC France"),
        ("2017", "Cerberus acquires\nGE Money →\nMy Money Bank"),
        ("2024", "CCF acquisition\nfrom HSBC;\nCCF Group formed"),
    ]
    tl_buf = make_timeline(events, figsize=(6.2, 1.8))
    slide.shapes.add_picture(tl_buf, Inches(Z1X), Inches(ZT+0.25), Inches(Z1W), Inches(ZH-0.35))

    # ── ZOOM 2: LOAN & DEPOSIT MIX ──
    add_tb(slide, Z2X, ZT, Z2W, 0.2, "Loans & Deposits breakdown (Dec-24)", sz=10, bold=True, color=PP_GREEN_DARK)

    loans_buf = make_pie(
        ["Home loans", "Debt consol.", "Auto & Conso", "Prof. mortgages", "Others"],
        [62, 19, 7, 7, 5], MPL[:5], title="Loans (€18.3bn)", figsize=(2.6, 1.6))
    slide.shapes.add_picture(loans_buf, Inches(Z2X), Inches(ZT+0.25), Inches(Z2W/2-0.05), Inches(ZH-0.35))

    dep_buf = make_pie(
        ["Current accts", "Regulated", "Non-regulated", "Term", "Brokered retail", "Brokered corp."],
        [39, 26, 16, 8, 6, 6], MPL[:6], title="Deposits (€20.9bn)", figsize=(2.6, 1.6))
    slide.shapes.add_picture(dep_buf, Inches(Z2X+Z2W/2+0.05), Inches(ZT+0.25), Inches(Z2W/2-0.05), Inches(ZH-0.35))

    # ── NOTES ──
    notes = ("Notes: (1) Excl. CDI amortisation (€148m in 2024). (2) Excl. acquisition gain (€2,466m), restructuring costs, CCF project costs, "
             "exceptional swap gains/losses. (3) 2021-2023: My Money Group perimeter only (pre-HSBC France acquisition). 2024 financials unaudited. "
             "Sources: CCF Group Investor Presentation FY2024, Company information, Moody's Credit Opinion Jan 2026.")
    add_tb(slide, M, NT, SW-2*M, 0.25, notes, sz=5.5, color=PP_GRAY)

    # ── FOOTER (BNP Paribas style) ──
    add_rect(slide, 0, FT, SW, FH, PP_GREEN_DARK)
    # Left: BNP branding
    tb_l = slide.shapes.add_textbox(Inches(M+0.05), Inches(FT+0.06), Inches(5), Inches(0.22))
    tf_l = tb_l.text_frame; tf_l.word_wrap = False
    p_l = tf_l.paragraphs[0]
    r_bnp = p_l.add_run(); r_bnp.text = "BNP PARIBAS"; r_bnp.font.size = Pt(8); r_bnp.font.bold = True
    r_bnp.font.color.rgb = PP_WHITE; r_bnp.font.name = "Calibri"
    r_tag = p_l.add_run(); r_tag.text = "    The bank for a changing world"; r_tag.font.size = Pt(6.5)
    r_tag.font.color.rgb = RGBColor(0xCC, 0xCC, 0xCC); r_tag.font.name = "Calibri"
    # Right: context
    add_tb(slide, SW-5, FT+0.06, 4.7, 0.22, "Company profile   |   CCF Group   |   April 2026   |   1",
           sz=6.5, color=RGBColor(0xCC, 0xCC, 0xCC), align=PP_ALIGN.RIGHT)

    path = os.path.join(OUTPUT_DIR, "ccf-profile.pptx")
    prs.save(path)
    print(f"PPTX saved: {path}")

# ══════════════════════════════════════════════════════════════
# PPTX CLEANUP — strip printerSettings & binary cruft
# ══════════════════════════════════════════════════════════════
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

# ══════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════
if __name__ == "__main__":
    build_excel()
    build_pptx()
    pptx_path = os.path.join(OUTPUT_DIR, "ccf-profile.pptx")
    clean_pptx(pptx_path)
    print("Cleaned PPTX (removed printerSettings)")
    print("\nDone. Files generated in:", OUTPUT_DIR)
