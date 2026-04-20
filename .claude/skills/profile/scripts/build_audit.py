#!/usr/bin/env python3
"""
Excel Audit Trail — Reference Implementation
==============================================
IB-style formatted workbook with native Excel formulas.
Claude reads this script and adapts it with actual company data.

Dependencies: pip install openpyxl
"""

import sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, numbers
from openpyxl.utils import get_column_letter

# ══════════════════════════════════════════════════════════════════
# BNP PARIBAS COLOR PALETTE
# ══════════════════════════════════════════════════════════════════
GREEN_DARK   = "00583D"
GREEN_MID    = "00915A"
GREEN_LIGHT  = "B7E4C7"
GREEN_BG     = "E8F5E9"
WHITE        = "FFFFFF"
LIGHT_GRAY   = "F5F5F5"
RED          = "C0392B"
BLUE_LINK    = "0563C1"
BLACK        = "1A1A1A"

# ══════════════════════════════════════════════════════════════════
# STYLE DEFINITIONS
# ══════════════════════════════════════════════════════════════════
HEADER_FONT  = Font(name="Calibri", size=10, bold=True, color=WHITE)
HEADER_FILL  = PatternFill(start_color=GREEN_DARK, end_color=GREEN_DARK, fill_type="solid")
SECTION_FONT = Font(name="Calibri", size=9, bold=True, italic=True, color=GREEN_MID)
DATA_FONT    = Font(name="Calibri", size=9, color=BLACK)
BOLD_FONT    = Font(name="Calibri", size=9, bold=True, color=BLACK)
SOURCE_FONT  = Font(name="Calibri", size=8, color=BLUE_LINK)
CAGR_FILL    = PatternFill(start_color=GREEN_BG, end_color=GREEN_BG, fill_type="solid")
ALT_FILL     = PatternFill(start_color=LIGHT_GRAY, end_color=LIGHT_GRAY, fill_type="solid")
NEG_FONT     = Font(name="Calibri", size=9, color=RED)
NEG_BOLD     = Font(name="Calibri", size=9, bold=True, color=RED)

THIN_BOTTOM  = Border(bottom=Side(style="thin", color="CCCCCC"))
SUBTOTAL_TOP = Border(top=Side(style="thin", color=BLACK), bottom=Side(style="thin", color="CCCCCC"))
HEADER_BORDER = Border(bottom=Side(style="medium", color=GREEN_DARK))

CENTER = Alignment(horizontal="center", vertical="center")
RIGHT  = Alignment(horizontal="right", vertical="center")
LEFT   = Alignment(horizontal="left", vertical="center")

# Number formats
FMT_NUMBER    = '#,##0'
FMT_NUMBER_1D = '#,##0.0'
FMT_PCT       = '0.0%'
FMT_NEG       = '#,##0;(#,##0)'
FMT_BPS       = '0"bps"'
FMT_PP        = '0.0"pp"'

# ══════════════════════════════════════════════════════════════════
# COMPANY DATA — Claude replaces this entire section
# ══════════════════════════════════════════════════════════════════
COMPANY_NAME = "Sample Bank SA"
CURRENCY     = "€m"
FYE          = "31/12"
YEARS        = ["2021a", "2022a", "2023a", "2024a"]
CAGR_LABEL   = "'21-'24"
CAGR_N       = 3  # number of periods for CAGR exponent

# Output path
OUTPUT_PATH  = sys.argv[1] if len(sys.argv) > 1 else "profiles/sample-bank/sample-bank-audit.xlsx"

# ══════════════════════════════════════════════════════════════════
# HELPERS
# ══════════════════════════════════════════════════════════════════
def col(n):
    """1-indexed column number to letter."""
    return get_column_letter(n)

def apply_header_row(ws, row, headers):
    """Format a header row with dark green background."""
    for c, text in enumerate(headers, 1):
        cell = ws.cell(row=row, column=c, value=text)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = CENTER if c > 2 else LEFT
        cell.border = HEADER_BORDER

def apply_section_label(ws, row, label, num_cols):
    """Insert an italic green section label (P&L, Balance sheet, KPIs)."""
    cell = ws.cell(row=row, column=1, value=label)
    cell.font = SECTION_FONT
    for c in range(1, num_cols + 1):
        ws.cell(row=row, column=c).border = Border(bottom=Side(style="dotted", color="CCCCCC"))

def write_data_row(ws, row, metric, source, values, is_bold=False, is_subtotal=False, fmt=FMT_NEG):
    """Write a data row with proper formatting."""
    num_cols = 2 + len(values) + 1  # metric + source + years + cagr

    # Metric name
    cell_name = ws.cell(row=row, column=1, value=metric)
    cell_name.font = BOLD_FONT if (is_bold or is_subtotal) else DATA_FONT
    cell_name.alignment = LEFT

    # Source reference
    cell_src = ws.cell(row=row, column=2, value=source)
    cell_src.font = SOURCE_FONT
    cell_src.alignment = LEFT

    # Year values (can be numbers or Excel formula strings)
    for i, val in enumerate(values):
        cell = ws.cell(row=row, column=3 + i, value=val)
        cell.alignment = RIGHT
        cell.number_format = fmt

        # Determine font based on value
        if isinstance(val, (int, float)) and val < 0:
            cell.font = NEG_BOLD if is_bold else NEG_FONT
        else:
            cell.font = BOLD_FONT if (is_bold or is_subtotal) else DATA_FONT

    # Borders
    border = SUBTOTAL_TOP if is_subtotal else THIN_BOTTOM
    for c in range(1, num_cols + 1):
        ws.cell(row=row, column=c).border = border

def write_cagr_formula(ws, row, first_data_col, last_data_col, cagr_col, n_years, fmt=FMT_PCT):
    """Write a CAGR formula: =(last/first)^(1/n)-1"""
    fc = col(first_data_col)
    lc = col(last_data_col)
    formula = f'=({lc}{row}/{fc}{row})^(1/{n_years})-1'
    cell = ws.cell(row=row, column=cagr_col, value=formula)
    cell.number_format = fmt
    cell.fill = CAGR_FILL
    cell.alignment = RIGHT
    cell.font = BOLD_FONT

def write_delta_formula(ws, row, first_data_col, last_data_col, cagr_col, fmt=FMT_PP):
    """Write a delta formula for KPIs: =last - first (in pp)."""
    fc = col(first_data_col)
    lc = col(last_data_col)
    formula = f'={lc}{row}-{fc}{row}'
    cell = ws.cell(row=row, column=cagr_col, value=formula)
    cell.number_format = fmt
    cell.fill = CAGR_FILL
    cell.alignment = RIGHT
    cell.font = BOLD_FONT

def auto_width(ws, num_cols):
    """Set reasonable column widths."""
    widths = {1: 28, 2: 22}  # metric and source columns
    for c in range(1, num_cols + 1):
        ws.column_dimensions[col(c)].width = widths.get(c, 14)

# ══════════════════════════════════════════════════════════════════
# BUILD WORKBOOK
# ══════════════════════════════════════════════════════════════════
def build():
    wb = Workbook()
    n_years = len(YEARS)
    first_data = 3                    # column C
    last_data  = 3 + n_years - 1      # column F (for 4 years)
    cagr_col   = last_data + 1        # column G

    headers = ["Metric", "Source"] + YEARS + [f"{CAGR_LABEL}\nCAGR"]
    num_cols = len(headers)

    # ─── FINANCIALS SHEET ─────────────────────────────────────────
    ws = wb.active
    ws.title = "Financials"
    ws.sheet_properties.tabColor = GREEN_DARK

    # Title row
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=num_cols)
    title_cell = ws.cell(row=1, column=1, value=f"{COMPANY_NAME} — Financial Audit Trail ({CURRENCY}, FYE {FYE})")
    title_cell.font = Font(name="Calibri", size=12, bold=True, color=GREEN_DARK)
    title_cell.alignment = LEFT

    # Header row
    apply_header_row(ws, 2, headers)
    r = 3  # current row pointer

    # ── P&L SECTION ──
    apply_section_label(ws, r, "P&L", num_cols); r += 1

    # --- RAW DATA ROWS ---
    # Claude replaces these with actual company data.
    # For raw data: pass the numeric values directly.
    # For computed rows: pass Excel formula strings.

    # Example: Net interest income (raw data from annual report)
    write_data_row(ws, r, "Net interest income", "AR 2024 p.12", [23, 27, 35, 36])
    write_cagr_formula(ws, r, first_data, last_data, cagr_col, CAGR_N)
    nii_row = r; r += 1

    # Example: Net commission income (raw data)
    write_data_row(ws, r, "Net commission income", "AR 2024 p.12", [114, 119, 105, 137])
    write_cagr_formula(ws, r, first_data, last_data, cagr_col, CAGR_N)
    nci_row = r; r += 1

    # Example: Trading income (raw data)
    write_data_row(ws, r, "Trading income", "AR 2024 p.12", [3, 4, 4, 5])
    write_cagr_formula(ws, r, first_data, last_data, cagr_col, CAGR_N)
    ti_row = r; r += 1

    # Example: Net banking income (SUBTOTAL — Excel SUM formula)
    nbi_formulas = [f'={col(c)}{nii_row}+{col(c)}{nci_row}+{col(c)}{ti_row}' for c in range(first_data, last_data + 1)]
    write_data_row(ws, r, "Net banking income", "Sum", nbi_formulas, is_subtotal=True)
    write_cagr_formula(ws, r, first_data, last_data, cagr_col, CAGR_N)
    nbi_row = r; r += 1

    # Example: Operating expenses (raw data, negative)
    write_data_row(ws, r, "Operating expenses", "AR 2024 p.15", [-110, -120, -130, -140])
    write_cagr_formula(ws, r, first_data, last_data, cagr_col, CAGR_N)
    opex_row = r; r += 1

    # Example: Cost of risk (raw data)
    write_data_row(ws, r, "Cost of risk", "AR 2024 p.15", [-2, -1, -3, -2])
    write_cagr_formula(ws, r, first_data, last_data, cagr_col, CAGR_N)
    cor_row = r; r += 1

    # Example: PBT (computed from NBI + OpEx + CoR)
    pbt_formulas = [f'={col(c)}{nbi_row}+{col(c)}{opex_row}+{col(c)}{cor_row}' for c in range(first_data, last_data + 1)]
    write_data_row(ws, r, "Profit before tax", "Computed", pbt_formulas)
    write_cagr_formula(ws, r, first_data, last_data, cagr_col, CAGR_N)
    pbt_row = r; r += 1

    # Example: Net income (raw data, bold)
    write_data_row(ws, r, "Net income", "AR 2024 p.18", [21, 17, 12, 20], is_bold=True)
    write_cagr_formula(ws, r, first_data, last_data, cagr_col, CAGR_N)
    ni_row = r; r += 1

    r += 1  # blank row

    # ── BALANCE SHEET SECTION ──
    apply_section_label(ws, r, "Balance sheet", num_cols); r += 1

    write_data_row(ws, r, "Total assets", "AR 2024 p.22", [2656, 3004, 4177, 4396])
    write_cagr_formula(ws, r, first_data, last_data, cagr_col, CAGR_N)
    ta_row = r; r += 1

    write_data_row(ws, r, "Net loans to customers", "AR 2024 p.24", [1245, 1561, 2038, 1624])
    write_cagr_formula(ws, r, first_data, last_data, cagr_col, CAGR_N)
    loans_row = r; r += 1

    write_data_row(ws, r, "Customer deposits", "AR 2024 p.25", [1092, 1082, 1687, 2322])
    write_cagr_formula(ws, r, first_data, last_data, cagr_col, CAGR_N)
    dep_row = r; r += 1

    write_data_row(ws, r, "Shareholders' equity", "AR 2024 p.26", [161, 178, 261, 276])
    write_cagr_formula(ws, r, first_data, last_data, cagr_col, CAGR_N)
    eq_row = r; r += 1

    write_data_row(ws, r, "Tangible book value", "AR 2024 p.26", [155, 170, 250, 265])
    write_cagr_formula(ws, r, first_data, last_data, cagr_col, CAGR_N)
    tbv_row = r; r += 1

    r += 1  # blank row

    # ── KPIs SECTION ──
    apply_section_label(ws, r, "KPIs", num_cols); r += 1

    # CIR = |OpEx| / NBI (Excel formula referencing P&L rows)
    cir_formulas = [f'=-{col(c)}{opex_row}/{col(c)}{nbi_row}' for c in range(first_data, last_data + 1)]
    write_data_row(ws, r, "Cost / income ratio", f"={col(first_data)}{opex_row}/{col(first_data)}{nbi_row}", cir_formulas, fmt=FMT_PCT)
    write_delta_formula(ws, r, first_data, last_data, cagr_col)
    cir_row = r; r += 1

    # ROTE = NI / avg TBV (simplified: NI / TBV)
    rote_formulas = [f'={col(c)}{ni_row}/{col(c)}{tbv_row}' for c in range(first_data, last_data + 1)]
    write_data_row(ws, r, "ROTE", f"=NI/TBV", rote_formulas, fmt=FMT_PCT)
    write_delta_formula(ws, r, first_data, last_data, cagr_col)
    rote_row = r; r += 1

    # NBI YoY growth
    nbig_formulas = ['n.a.'] + [f'=({col(c)}{nbi_row}/{col(c-1)}{nbi_row})-1' for c in range(first_data + 1, last_data + 1)]
    write_data_row(ws, r, "NBI YoY growth", "Computed", nbig_formulas, fmt=FMT_PCT)
    # No CAGR for growth — use average or leave blank
    r += 1

    # Loan-to-deposit ratio
    ltd_formulas = [f'={col(c)}{loans_row}/{col(c)}{dep_row}' for c in range(first_data, last_data + 1)]
    write_data_row(ws, r, "Loan-to-deposit ratio", "Computed", ltd_formulas, fmt=FMT_PCT)
    write_delta_formula(ws, r, first_data, last_data, cagr_col)
    r += 1

    # Set column widths
    auto_width(ws, num_cols)

    # Freeze panes (freeze header + metric column)
    ws.freeze_panes = "C3"

    # ─── SOURCES SHEET ────────────────────────────────────────────
    ws_src = wb.create_sheet("Sources")
    ws_src.sheet_properties.tabColor = GREEN_MID

    src_headers = ["#", "Source Name", "URL", "Local File", "Date Accessed", "Pages / Sections Used", "Notes"]
    apply_header_row(ws_src, 1, src_headers)

    # Claude fills in actual sources — example rows below
    sources = [
        [1, "Annual Report 2024", "https://example.com/ar2024.pdf", "sources/annual-report-2024.pdf", "2026-04-17", "pp. 12, 15, 18, 22-26", "Consolidated IFRS"],
        [2, "Pillar 3 Report 2024", "https://example.com/p3-2024.pdf", "sources/pillar3-report-2024.pdf", "2026-04-17", "pp. 5-8", "CET1, RWA data"],
        [3, "Company website — Governance", "https://example.com/governance", "—", "2026-04-17", "Management page", "CEO, CFO bios"],
    ]

    for i, src_row in enumerate(sources):
        r_src = i + 2
        for c, val in enumerate(src_row, 1):
            cell = ws_src.cell(row=r_src, column=c, value=val)
            cell.font = DATA_FONT
            cell.alignment = LEFT
            cell.border = THIN_BOTTOM
        # Make URL blue
        ws_src.cell(row=r_src, column=3).font = SOURCE_FONT

    # Source column widths
    src_widths = {1: 5, 2: 30, 3: 45, 4: 35, 5: 16, 6: 30, 7: 25}
    for c, w in src_widths.items():
        ws_src.column_dimensions[col(c)].width = w

    return wb


# ══════════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════════
if __name__ == "__main__":
    wb = build()
    wb.save(OUTPUT_PATH)
    print(f"Audit trail saved to: {OUTPUT_PATH}")
