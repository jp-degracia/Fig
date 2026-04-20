#!/usr/bin/env python3
"""Argenta Bank- en Verzekeringsgroep / Argenta Spaarbank — Profile Generator.
Generates: Excel audit trail + 2-slide PowerPoint + PDF.
"""
import os, sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from pptx import Presentation

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
ROOT_DIR = os.path.abspath(os.path.join(SCRIPT_DIR, "..", ".."))
sys.path.insert(0, os.path.join(ROOT_DIR, ".claude/skills/profile/scripts"))
import build_slide as bs  # shared slide + PDF helpers

# ─── Company data ────────────────────────────────────────────────
SLUG = "argenta"
COMPANY_NAME = "Argenta Bank- en Verzekeringsgroep"
COMPANY_SHORT = "Argenta"
LOGO_TEXT = "ARGENTA"
PROFILE_DATE = "April 2026"

YEARS = ["2021a", "2022a", "2023a", "2024a"]

# In €m — Argenta Spaarbank consolidated (banking subsidiary), from Spaarbank
# annual reports and Pillar 3 disclosures 2021-2024.
FIN_DATA = {
    # P&L
    "Net interest income":   [730, 742, 841, 777],
    "Net fee & commission":  [ 50,  51,  60,  71],
    "Trading & other":       [ 25,  21,  27,  70],
    # Subtotal NBI computed via formula
    "Operating expenses":    [-355, -382, -390, -382],
    "Cost of risk":          [-1.4,  0.0, -0.1, -0.5],
    # Profit before tax computed
    # Net profit hard-coded from reported
    "Net profit":            [268, 238, 310, 327],
    # Balance sheet
    "Loans to customers":    [37954, 40664, 42013, 44049],
    "Customer deposits":     [39979, 41815, 42421, 43679],
    "Shareholders' equity":  [3159, 3101, 3537, 3780],
    "RWA":                   [11579, 11689, 12766, 10700],
    "CET1 capital":          [2505, 2571, 2860, 3073],
}

SOURCES = [
    ("Argenta BVg — Integrated Annual Report 2024",
     "https://www.argenta.eu/content/dam/argenta/over-argenta/jaarverslagen/2024/argenta-bank-en-verzekeringsgroep-annual-report-2024.pdf",
     "sources/argenta-bvg-annual-report-2024.pdf",
     "Group financials, governance, strategy"),
    ("Argenta Spaarbank — Annual Report 2024",
     "https://www.argenta.eu/content/dam/argenta/over-argenta/jaarverslagen/2024/argenta-spaarbank-annual-report-2024.pdf",
     "sources/argenta-spaarbank-annual-report-2024.pdf",
     "P&L, BS, KPIs FY24 + comparatives"),
    ("Argenta BVg — Pillar 3 Disclosures 2024",
     "https://www.argenta.eu/content/dam/argenta/over-argenta/jaarverslagen/2024/pillar-3-disclosures-2024.pdf",
     "sources/argenta-pillar3-2024.pdf",
     "CET1, RWA, leverage, liquidity"),
    ("Argenta Spaarbank — FY2024 Investor Results",
     "https://www.argenta.eu/content/dam/argenta-eu-site/financial-information/2025/argenta-spaarbank-financial-results-full-year-2024.pdf",
     "sources/argenta-spaarbank-fy2024-results.pdf",
     "FY24 headline figures, KPIs"),
    ("Argenta — Strategy press release March 2025",
     "https://www.argenta.eu/content/dam/argenta-eu-site/news-documents/2025/argenta-strategy-delivers-strong-results-in-2024.pdf",
     "sources/argenta-strategy-press-release-mar2025.pdf",
     "Commentary on FY24 results, strategy"),
    ("S&P Global Ratings — Argenta Spaarbank, 17 April 2025",
     "https://www.argenta.eu/content/dam/argenta-eu-site/news-documents/2025/RatingsDirect_Argenta_Apr-17-2025.pdf",
     "sources/argenta-sp-credit-opinion-apr2025.pdf",
     "Credit profile, peer positioning"),
]

# ─── Excel styling ───────────────────────────────────────────────
XL_DARK = "00583D"; XL_MID = "00915A"; XL_BG = "E8F5E9"; XL_WHITE = "FFFFFF"
XL_BLUE = "0563C1"; XL_BLACK = "1A1A1A"

H_FONT  = Font(name="Calibri", size=10, bold=True, color=XL_WHITE)
H_FILL  = PatternFill("solid", fgColor=XL_DARK)
S_FONT  = Font(name="Calibri", size=9, bold=True, italic=True, color=XL_MID)
D_FONT  = Font(name="Calibri", size=9, color=XL_BLACK)
B_FONT  = Font(name="Calibri", size=9, bold=True, color=XL_BLACK)
SRC_FONT = Font(name="Calibri", size=8, color=XL_BLUE)
CAGR_FILL = PatternFill("solid", fgColor=XL_BG)
HDR_B    = Border(bottom=Side(style="medium", color=XL_DARK))
SUB_B    = Border(top=Side(style="thin", color=XL_BLACK), bottom=Side(style="thin", color="CCCCCC"))
THIN_B   = Border(bottom=Side(style="thin", color="E0E0E0"))
C_ALIGN  = Alignment(horizontal="center", vertical="center")
R_ALIGN  = Alignment(horizontal="right", vertical="center")
L_ALIGN  = Alignment(horizontal="left", vertical="center")


def build_excel(out_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Financials"
    ws.sheet_properties.tabColor = XL_DARK

    headers = ["Metric", "Source"] + YEARS + ["'21-'24 CAGR"]
    NC = len(headers)
    FC, LC, CC = 3, 6, 7  # data cols C..F, CAGR G

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=NC)
    c = ws.cell(1, 1, f"{COMPANY_NAME} — Financial Audit Trail (€m, FYE 31/12, Argenta Spaarbank consolidated)")
    c.font = Font(name="Calibri", size=12, bold=True, color=XL_DARK)

    for i, h in enumerate(headers, 1):
        c = ws.cell(2, i, h); c.font = H_FONT; c.fill = H_FILL; c.border = HDR_B
        c.alignment = C_ALIGN if i > 2 else L_ALIGN

    ws.column_dimensions['A'].width = 30
    ws.column_dimensions['B'].width = 40
    for j in range(FC, CC+1):
        ws.column_dimensions[get_column_letter(j)].width = 12

    r = [3]  # mutable row counter

    def section(label):
        c = ws.cell(r[0], 1, label); c.font = S_FONT
        for j in range(1, NC+1):
            ws.cell(r[0], j).border = Border(bottom=Side(style="dotted", color="CCCCCC"))
        r[0] += 1

    def data_row(name, src, vals=None, formula=None, bold=False, fmt='#,##0', is_pct=False):
        ws.cell(r[0], 1, name).font = B_FONT if bold else D_FONT
        ws.cell(r[0], 1).alignment = L_ALIGN
        ws.cell(r[0], 2, src).font = SRC_FONT
        if vals is not None:
            for i, v in enumerate(vals):
                cc = ws.cell(r[0], FC+i); cc.value = v
                cc.font = B_FONT if bold else D_FONT
                cc.alignment = R_ALIGN; cc.number_format = fmt
        elif formula is not None:
            for i in range(4):
                cc = ws.cell(r[0], FC+i)
                cc.value = formula(FC+i)
                cc.font = B_FONT if bold else D_FONT
                cc.alignment = R_ALIGN; cc.number_format = fmt
        # CAGR
        cagr_cell = ws.cell(r[0], CC)
        cagr_cell.alignment = R_ALIGN
        cagr_cell.font = B_FONT if bold else D_FONT
        cagr_cell.fill = CAGR_FILL
        fc, lc = get_column_letter(FC), get_column_letter(LC)
        if is_pct:
            cagr_cell.value = f"={lc}{r[0]}-{fc}{r[0]}"
            cagr_cell.number_format = '0.0"pp"'
        else:
            cagr_cell.value = f"=IFERROR(({lc}{r[0]}/{fc}{r[0]})^(1/3)-1,NA())"
            cagr_cell.number_format = '0.0%'
        if bold:
            for j in range(1, NC+1):
                ws.cell(r[0], j).border = SUB_B
        else:
            for j in range(1, NC+1):
                if ws.cell(r[0], j).border.bottom.style != "thin":
                    ws.cell(r[0], j).border = THIN_B
        r[0] += 1

    def subtotal_row(name, src, src_rows, bold=True, fmt='#,##0'):
        ws.cell(r[0], 1, name).font = B_FONT if bold else D_FONT
        ws.cell(r[0], 2, src).font = SRC_FONT
        for i in range(4):
            col_letter = get_column_letter(FC+i)
            formula = "=" + "+".join(f"{col_letter}{rr}" for rr in src_rows)
            cc = ws.cell(r[0], FC+i); cc.value = formula
            cc.font = B_FONT if bold else D_FONT
            cc.alignment = R_ALIGN; cc.number_format = fmt
        cagr_cell = ws.cell(r[0], CC)
        fc, lc = get_column_letter(FC), get_column_letter(LC)
        cagr_cell.value = f"=IFERROR(({lc}{r[0]}/{fc}{r[0]})^(1/3)-1,NA())"
        cagr_cell.number_format = '0.0%'
        cagr_cell.font = B_FONT if bold else D_FONT
        cagr_cell.alignment = R_ALIGN; cagr_cell.fill = CAGR_FILL
        for j in range(1, NC+1):
            ws.cell(r[0], j).border = SUB_B
        r[0] += 1

    # ── P&L section ────────────────────────────────────────────
    section("Income statement")
    data_row("Net interest income",    "Spaarbank AR 2024, p. 1 / ICR",  FIN_DATA["Net interest income"])
    r_nii = r[0] - 1
    data_row("Net fee & commission",   "Spaarbank AR 2024, p. 1 / ICR",  FIN_DATA["Net fee & commission"])
    r_nfc = r[0] - 1
    data_row("Trading & other income", "Spaarbank AR 2024, p. 1 / ICR",  FIN_DATA["Trading & other"])
    r_tr  = r[0] - 1
    subtotal_row("Net banking income (NBI)", "= NII + NFC + Other",
                 [r_nii, r_nfc, r_tr])
    r_nbi = r[0] - 1
    data_row("Operating expenses",    "Spaarbank AR 2024, p. 1 / ICR",  FIN_DATA["Operating expenses"])
    r_opex = r[0] - 1
    data_row("Cost of risk",          "Spaarbank AR 2024, p. 1 / ICR",  FIN_DATA["Cost of risk"])
    r_cor = r[0] - 1
    subtotal_row("Profit before tax", "= NBI + OpEx + CoR",
                 [r_nbi, r_opex, r_cor])
    r_pbt = r[0] - 1
    data_row("Net profit",             "Strategy PR Mar 2025 / AR 2024", FIN_DATA["Net profit"], bold=True)
    r_ni = r[0] - 1

    # ── Balance sheet ──────────────────────────────────────────
    section("Balance sheet")
    data_row("Loans to customers",     "Spaarbank AR 2024, BS / Pillar 3",   FIN_DATA["Loans to customers"])
    r_loans = r[0] - 1
    data_row("Customer deposits",      "Spaarbank AR 2024, BS",              FIN_DATA["Customer deposits"])
    r_dep = r[0] - 1
    data_row("Shareholders' equity",   "Spaarbank AR 2024, BS",              FIN_DATA["Shareholders' equity"])
    r_eq = r[0] - 1
    data_row("RWA",                    "Pillar 3 2024",                      FIN_DATA["RWA"])
    r_rwa = r[0] - 1
    data_row("CET1 capital",           "Pillar 3 2024",                      FIN_DATA["CET1 capital"])
    r_cet1 = r[0] - 1

    # ── KPIs (as formulas) ─────────────────────────────────────
    section("KPIs")
    # Cost-to-income = -OpEx / NBI
    ws.cell(r[0], 1, "Cost-to-income").font = D_FONT
    ws.cell(r[0], 2, f"= -OpEx / NBI").font = SRC_FONT
    for i in range(4):
        col = get_column_letter(FC+i)
        cc = ws.cell(r[0], FC+i); cc.value = f"=-{col}{r_opex}/{col}{r_nbi}"
        cc.font = D_FONT; cc.alignment = R_ALIGN; cc.number_format = '0.0%'
    lc = get_column_letter(LC); fc = get_column_letter(FC)
    cg = ws.cell(r[0], CC); cg.value = f"={lc}{r[0]}-{fc}{r[0]}"; cg.number_format = '0.0"pp"'
    cg.font = D_FONT; cg.alignment = R_ALIGN; cg.fill = CAGR_FILL
    for j in range(1, NC+1): ws.cell(r[0], j).border = THIN_B
    r[0] += 1

    # RoE = Net profit / avg equity (using prior-year equity where avail = simple endpoint ratio here)
    ws.cell(r[0], 1, "RoE").font = D_FONT
    ws.cell(r[0], 2, f"= Net profit / Equity").font = SRC_FONT
    for i in range(4):
        col = get_column_letter(FC+i)
        cc = ws.cell(r[0], FC+i); cc.value = f"={col}{r_ni}/{col}{r_eq}"
        cc.font = D_FONT; cc.alignment = R_ALIGN; cc.number_format = '0.0%'
    cg = ws.cell(r[0], CC); cg.value = f"={lc}{r[0]}-{fc}{r[0]}"; cg.number_format = '0.0"pp"'
    cg.font = D_FONT; cg.alignment = R_ALIGN; cg.fill = CAGR_FILL
    for j in range(1, NC+1): ws.cell(r[0], j).border = THIN_B
    r[0] += 1

    # CET1 ratio = CET1 capital / RWA
    ws.cell(r[0], 1, "CET1 ratio").font = D_FONT
    ws.cell(r[0], 2, "= CET1 capital / RWA").font = SRC_FONT
    for i in range(4):
        col = get_column_letter(FC+i)
        cc = ws.cell(r[0], FC+i); cc.value = f"={col}{r_cet1}/{col}{r_rwa}"
        cc.font = D_FONT; cc.alignment = R_ALIGN; cc.number_format = '0.0%'
    cg = ws.cell(r[0], CC); cg.value = f"={lc}{r[0]}-{fc}{r[0]}"; cg.number_format = '0.0"pp"'
    cg.font = D_FONT; cg.alignment = R_ALIGN; cg.fill = CAGR_FILL
    for j in range(1, NC+1): ws.cell(r[0], j).border = THIN_B
    r[0] += 1

    # Loans / Deposits
    ws.cell(r[0], 1, "Loans-to-deposits").font = D_FONT
    ws.cell(r[0], 2, "= Loans / Deposits").font = SRC_FONT
    for i in range(4):
        col = get_column_letter(FC+i)
        cc = ws.cell(r[0], FC+i); cc.value = f"={col}{r_loans}/{col}{r_dep}"
        cc.font = D_FONT; cc.alignment = R_ALIGN; cc.number_format = '0.0%'
    cg = ws.cell(r[0], CC); cg.value = f"={lc}{r[0]}-{fc}{r[0]}"; cg.number_format = '0.0"pp"'
    cg.font = D_FONT; cg.alignment = R_ALIGN; cg.fill = CAGR_FILL
    for j in range(1, NC+1): ws.cell(r[0], j).border = THIN_B
    r[0] += 1

    # ── Sources sheet ──────────────────────────────────────────
    ws2 = wb.create_sheet("Sources")
    ws2.sheet_properties.tabColor = XL_MID
    ws2.cell(1, 1, f"{COMPANY_NAME} — Source Documents").font = Font(
        name="Calibri", size=12, bold=True, color=XL_DARK)
    hdr2 = ["Source", "URL", "Local path", "Usage"]
    for i, h in enumerate(hdr2, 1):
        c = ws2.cell(2, i, h); c.font = H_FONT; c.fill = H_FILL; c.border = HDR_B
    for i, (name, url, path, usage) in enumerate(SOURCES, 3):
        ws2.cell(i, 1, name).font = D_FONT
        ws2.cell(i, 2, url).font = SRC_FONT
        ws2.cell(i, 3, path).font = D_FONT
        ws2.cell(i, 4, usage).font = D_FONT
    ws2.column_dimensions['A'].width = 40
    ws2.column_dimensions['B'].width = 80
    ws2.column_dimensions['C'].width = 50
    ws2.column_dimensions['D'].width = 40

    wb.save(out_path)


def build_pptx(out_path):
    # Patch shared data in build_slide to reflect Argenta
    bs.COMPANY_NAME = COMPANY_NAME
    bs.COMPANY_SHORT = COMPANY_SHORT
    bs.LOGO_TEXT = LOGO_TEXT
    bs.PROFILE_DATE = PROFILE_DATE
    bs.FOOTER_TEXT = "Company profile"

    bs.MANAGEMENT = [
        ("Peter Devlies", "CEO (since Jan 2023)"),
        ("Geert Ameloot", "CFO"),
        ("Christian Van Rompuy", "Chair of the Board"),
    ]
    bs.KEY_METRICS = [
        ("€64bn",  "Funds under management"),
        ("€327m",  "Net profit FY24"),
        ("28.7%",  "CET1 ratio (Group)"),
        ("~3,900", "Employees"),
        ("~1.7m",  "Clients"),
    ]
    bs.OVERVIEW_BULLETS = [
        ("Founded in 1956", "by Karel Van Rompuy in Antwerp, Argenta is a Belgian family-owned bank-insurer focused on retail savings, mortgages and insurance — 4th Belgian bank by deposits with ~9% market share"),
        ("Two operating pillars", "— Argenta Spaarbank (banking) and Argenta Assuranties (insurance) — plus a growing Dutch franchise via Argenta Nederland and an AM arm in Luxembourg"),
        ("Hybrid distribution model:", "~400 independent tied-agent branch offices across Belgium and the Netherlands, backed by a digital channel and a simple, low-cost product suite"),
        ("Delivered a record FY24", "with group net profit of €327m (+5.5% YoY), RoE 8.9%, CET1 climbing to 28.7% and FuM crossing €64bn — underpinned by strong mortgage origination"),
        ("Leadership transition in 2023", "with Peter Devlies succeeding Marc Lauwers as CEO; strategy focuses on selective Belgian/Dutch growth rather than cross-border M&A"),
    ]
    bs.FIN_TABLE_HEADER = ["In €m — FYE 31/12", "2021a", "2022a", "2023a", "2024a", "'21-'24\nCAGR"]
    bs.FIN_TABLE_ROWS = [
        ("Income statement", [], "section", False),
        ("Net interest income",  ["730", "742", "841", "777", "2.1%"], None, False),
        ("Net fee & commission", ["50", "51", "60", "71", "12.4%"], None, False),
        ("Other income",         ["25", "21", "27", "70", "40.8%"], None, False),
        ("Net banking income",   ["805", "814", "928", "918", "4.5%"], None, True),
        ("Operating expenses",   ["(355)", "(382)", "(390)", "(382)", "2.5%"], None, False),
        ("Cost of risk",         ["(1.4)", "0.0", "(0.1)", "(0.5)", "n.m."], None, False),
        ("Net profit",           ["268", "238", "310", "327", "6.8%"], None, True),
        ("Balance sheet", [], "section", False),
        ("Loans to customers",   ["37,954", "40,664", "42,013", "44,049", "5.1%"], None, False),
        ("Customer deposits",    ["39,979", "41,815", "42,421", "43,679", "3.0%"], None, False),
        ("Equity",               ["3,159", "3,101", "3,537", "3,780", "6.2%"], None, False),
        ("RWA",                  ["11,579", "11,689", "12,766", "10,700", "(2.6)%"], None, False),
        ("KPIs", [], "section", False),
        ("Cost-to-income",       ["44.1%", "46.9%", "42.0%", "41.6%", "(2.5)pp"], None, False),
        ("RoE",                  ["8.5%", "7.7%", "8.8%", "8.7%", "0.2pp"], None, False),
        ("CET1 ratio (Spaarbank)",["21.6%", "22.0%", "22.4%", "28.7%", "7.1pp"], None, False),
        ("Loans-to-deposits",    ["94.9%", "97.2%", "99.0%", "100.8%", "5.9pp"], None, False),
    ]
    bs.SHAREHOLDERS = [
        ("Investar (Van Rompuy family)", 87, bs.MPL_COLORS[0]),
        ("Argen-Co cv (cooperative)", 13, bs.MPL_COLORS[2]),
    ]

    bs.ZOOM1_TITLE = "Loans & Deposits breakdown (FY24)"
    bs.ZOOM1_TYPE  = "dual_pie"
    bs.ZOOM2_TITLE = "Group legal structure"
    bs.ZOOM2_TYPE  = "org_chart"
    bs.NOTES_TEXT  = "Notes: (1) FY24 Argenta Spaarbank figures. (2) Shareholding as per Investar / Argen-Co latest disclosures. CET1 (Spaarbank) 28.9% vs Group 28.7%. Sources: Argenta annual reports 2021-24, Pillar 3 2024, S&P credit opinion (Apr 2025)."

    # Mini-bandeau data
    bs.BANDEAU_HQ = "Antwerp, Belgium (Belgiëlei 49-53)"
    bs.BANDEAU_FOUNDED = "Founded 1956"
    bs.BANDEAU_EMPLOYEES = "~3,900 employees"
    bs.BANDEAU_REGULATOR = "Regulator: NBB / ECB (SSM)"
    bs.BANDEAU_STAKEHOLDER_NAME = "Peter Devlies"
    bs.BANDEAU_STAKEHOLDER_TITLE = "CEO (since Jan 2023)"
    bs.BANDEAU_STAKEHOLDER2_NAME = "Christian Van Rompuy"
    bs.BANDEAU_STAKEHOLDER2_TITLE = "Chair of the Board"
    bs.BANDEAU_STRUCTURE_BULLETS = [
        "Parent: Argenta Bank- en Verzekeringsgroep (BVg)",
        "Pillars: Argenta Spaarbank (bank) + Argenta Assuranties (insurance)",
        "Argenta Nederland for Dutch mortgages and savings; AM via LUX",
    ]
    bs.BANDEAU_KPIS = [
        ("€918m",   "FY24 Net banking income"),
        ("€327m",   "FY24 Net profit"),
        ("€44.0bn", "FY24 Loans to customers"),
        ("8.9%",    "FY24 RoE (Group)"),
        ("28.7%",   "FY24 CET1 ratio"),
        ("€43.7bn", "FY24 Customer deposits"),
    ]

    prs = bs.build()
    prs.save(out_path)
    bs.clean_pptx(out_path)


def main():
    out_xlsx = os.path.join(SCRIPT_DIR, f"{SLUG}-audit.xlsx")
    out_pptx = os.path.join(SCRIPT_DIR, f"{SLUG}-profile.pptx")
    build_excel(out_xlsx)
    print(f"Excel saved: {out_xlsx}")
    build_pptx(out_pptx)
    print(f"PPTX saved:  {out_pptx}")
    try:
        pdf = bs.pptx_to_pdf(out_pptx)
        print(f"PDF saved:   {pdf}")
    except Exception as e:
        print(f"PDF export failed: {e}")


if __name__ == "__main__":
    main()
