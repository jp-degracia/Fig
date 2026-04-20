---
name: profile
description: Generate an investment banking-style company profile (1-pager PowerPoint) for financial institutions used in M&A contexts. Includes Excel audit trail with sourced financials and native Excel formulas. Accepts company name and country of registration.
user-invocable: true
allowed-tools: WebSearch WebFetch Bash(open *) Bash(mkdir *) Bash(pip *) Bash(pip3 *) Bash(python *) Bash(python3 *) Bash(curl *) ToolSearch
argument-hint: [company-name] [country]
effort: max
---

# Financial Institution Profile Generator

Generate a single-page, investment-banking-quality **PowerPoint** company profile ("at a glance") for financial institutions, backed by a fully sourced **Excel audit trail** with native Excel formulas.

Output must match the visual standard of the reference screenshots in `screenshots/`.

## Workflow

1. **Parse** — Extract company name and country from `$ARGUMENTS`
2. **Research** — Gather all required data and download source documents
3. **Clarify** — Ask the user targeted questions (one at a time) until 95% confident
4. **Excel** — Generate the audit trail workbook with IB formatting and Excel formulas
5. **PowerPoint** — Generate the 2-slide deck (detailed 1-pager + mini-bandeau summary)
6. **PDF** — Convert the PPTX to PDF for portable viewing (iPad, email, mobile)
7. **Log** — Update the profile log

---

## Step 1: Parse Input

Extract from `$ARGUMENTS`:
- **Company name**: everything except the last word
- **Country of registration**: last word

If ambiguous, ask the user to confirm.

---

## Step 2: Research

### Data to Collect

| Category | Data Points |
|---|---|
| **Identity** | Full legal name, trade name, founding year, HQ location, country, parent group (if any), regulatory status |
| **Business** | Business model, products/services, client segments, distribution channels, number of employees, branches, AuM/total assets scale |
| **History** | Key milestones, M&A activity, ownership changes, strategic pivots |
| **Recent events** | Last 2-3 years of notable news: acquisitions, disposals, capital raises, strategic announcements |
| **Financials** | 3-4 years of consolidated annual accounts (P&L, balance sheet, KPIs) — see [financial-metrics.md](financial-metrics.md) for institution-type-specific metrics |
| **Management** | CEO, Chairman, CFO (or equivalent) — name + title, 2-3 individuals max |
| **Shareholding** | Major shareholders with percentages, shareholder type (family, institutional, state, cooperative, etc.) |
| **Zoom material** | Data for 2 zoom panels (see Zoom Selection below) |

### Research Sources

Search in this order of priority:

1. **Investor Relations page** — annual reports, Pillar 3 reports, press releases, presentations
2. **Regulatory filings** — local registry (e.g., RCS Luxembourg, KBO Belgium, Registre du Commerce France)
3. **Company website** — about page, governance, key figures
4. **Financial databases** — if publicly listed: Bloomberg, Reuters via news articles
5. **News** — recent press coverage for events and strategic context
6. **Rating agencies** — Moody's, S&P, Fitch press releases for financial highlights

### Download Source Documents

For every financial source used, **download the PDF** to the profile's sources folder:

```bash
mkdir -p profiles/[company-slug]/sources
curl -L -o "profiles/[company-slug]/sources/[descriptive-filename].pdf" "[url]"
```

Naming convention for saved files:
- `annual-report-YYYY.pdf` — annual report
- `pillar3-report-YYYY.pdf` — Pillar 3 / regulatory report
- `investor-presentation-YYYY.pdf` — investor deck
- `registration-document-YYYY.pdf` — URD / registration document
- `press-release-YYYY-MM-topic.pdf` — press releases

If a PDF cannot be downloaded directly (behind login, dynamic page), note it in the Sources sheet of the Excel with the URL and access instructions.

### For French / EU Companies

Use the **Pappers MCP tools** when available (use `ToolSearch` to find them):
- `recherche-entreprises` — find the company
- `informations-entreprise` — get company details
- `comptes-entreprise` — get filed accounts
- `cartographie-entreprise` — get group structure
- `recherche-dirigeants` — find directors/management
- `recherche-beneficiaires` — beneficial ownership

### Financial Data Guidelines

- Use **consolidated accounts** (not statutory/individual), IFRS preferred, local GAAP acceptable
- Prefer **annual** figures (FYE). If fiscal year ≠ calendar year, note it
- All monetary figures in **local currency** (€m, £m, $m, CHFm, etc.)
- Growth rates in **%**; KPI changes in **percentage points (pp)** or **basis points (bps)**
- If a year's data is restated or pro-forma, add a note
- Check Pillar 3 / regulatory reports specifically for CET1, RWA, leverage ratio

---

## Step 3: Clarify

Ask the user **one question at a time** using the `AskUserQuestion` tool. Continue until 95% confident.

### When to Ask

- **Entity identification**: Multiple entities with similar names, or unclear scope of consolidation
- **Consolidation scope**: Group vs. subsidiary, inclusion/exclusion of specific entities
- **Financial mismatches**: Different figures found across sources, or data gaps
- **Strategic emphasis**: What angle to highlight — growth story, turnaround, M&A platform, niche positioning
- **Zoom selection**: Which 2 zooms are most relevant (propose options based on available data)
- **Source conflicts**: Contradictory information across reports
- **Currency/accounting standard**: If multiple standards are available
- **Missing data**: Key metrics you cannot find publicly

### Question Format

Frame questions with context so the user can answer efficiently:
- State what you found
- Explain the ambiguity
- Propose options or your best guess
- Ask for confirmation or correction

---

## Step 4: Excel Audit Trail

### Setup

```bash
pip install openpyxl python-pptx matplotlib Pillow
```

### Read the Reference Script

Read the reference script at `${CLAUDE_SKILL_DIR}/scripts/build_audit.py` — it shows the exact IB-style formatting, color codes, Excel formula patterns, and sheet structure. Adapt it with the actual company data.

### Workbook Structure

| Sheet | Content |
|---|---|
| **Financials** | Combined P&L + Balance Sheet + KPIs with section headers. Columns: Metric \| Source \| Year1 \| Year2 \| Year3 \| Year4 \| CAGR/Delta |
| **Sources** | Detailed source documentation: source name, URL, download path, date accessed, pages/sections used |

### Critical Rules for Excel Formulas

**All computed values MUST use native Excel formulas, NOT Python-computed values:**

```python
# CORRECT — Excel formula
ws.cell(row=5, column=3).value = '=C2+C3+C4'           # NBI subtotal
ws.cell(row=5, column=7).value = '=(F5/C5)^(1/3)-1'    # CAGR
ws.cell(row=20, column=3).value = '=-C10/C5'            # CIR = OpEx/NBI

# WRONG — Python computation
ws.cell(row=5, column=3).value = 138  # Pre-computed in Python
```

**Formula types to use:**
- **Subtotals**: `=SUM(C2:C4)` or `=C2+C3+C4`
- **CAGR**: `=(F2/C2)^(1/3)-1` (adjust exponent for number of years)
- **KPIs**: Cross-reference P&L and BS rows, e.g., `=-C10/C5` for CIR
- **Deltas** (for KPIs in CAGR column): `=F20-C20` (in pp)
- **YoY growth**: `=(D2/C2)-1`

**Raw data** (values sourced directly from reports) should be entered as plain numbers, NOT formulas.

### IB Color Coding — BNP Paribas palette (hex values)

| Element | Color | Hex |
|---|---|---|
| Header row background | BNP dark green | `00583D` |
| Header text | White | `FFFFFF` |
| Section headers (P&L, BS, KPIs) | BNP medium green italic | `00915A` |
| Subtotal rows | Bold, top border | — |
| Source column text | Blue (hyperlink style) | `0563C1` |
| Negative values | Red in parentheses | `C0392B` |
| CAGR column background | Light green tint | `E8F5E9` |
| Alternating rows (optional) | Light gray | `F5F5F5` |

### Number Formats

| Data Type | Excel Format | Example |
|---|---|---|
| Monetary (€m) | `#,##0` | 1,234 |
| Monetary (1 decimal) | `#,##0.0` | 1,234.5 |
| Percentage | `0.0%` | 12.3% |
| Basis points | `0"bps"` | 50bps |
| Negative monetary | `#,##0;(#,##0)` | (42) |
| CAGR | `0.0%` | 7.2% |
| Delta (pp) | `0.0"pp"` | 3.2pp |

### Output

Save to: `profiles/[company-slug]/[company-slug]-audit.xlsx`

---

## Step 5: PowerPoint Deck

The deck has **2 slides**:

- **Slide 1** — the full IB 1-pager (detailed profile)
- **Slide 2** — a **mini-bandeau** summary card for quick reference / sharing

### Read the Reference Script

Read the reference script at `${CLAUDE_SKILL_DIR}/scripts/build_slide.py` — it shows the exact slide layout, positioning, fonts, and chart generation matching the screenshots. It builds both slides. Adapt it with the actual company data.

### Slide 1 Layout

The slide is **widescreen 16:9** (13.333" × 7.5"). Layout zones:

```
+------------------------------------------------------------------+
| [Company Name] at a glance                    [COMPANY LOGO]      |  ← Header bar (green)
+------------------------------------------------------------------+
|                |                    |                              |
| Key Management | Company Overview   | Financials Table             |
|   CEO          |  • Bullet 1       |   P&L rows                   |
|   CFO          |  • Bullet 2       |   BS rows                    |
|   Chairman     |  • Bullet 3       |   KPI rows                   |
|                |  • Bullet 4       |                              |
| Key Metrics    |  • Bullet 5       |                              |
|   Metric 1     |                    |                              |
|   Metric 2     |                    |                              |
|   Metric 3     |                    |                              |
|                |                    |                              |
| Shareholding   |                    |                              |
|   [pie chart]  |                    |                              |
+----------------+--------------------+----------------------------+
| Zoom 1 (chart + analysis)          | Zoom 2 (chart + analysis)    |
|                                    |                              |
+------------------------------------+------------------------------+
| Notes: (1)... Sources: ...                                        |
+------------------------------------------------------------------+
| [Footer]                                     | Date | Page       |  ← Footer bar (green)
+------------------------------------------------------------------+
```

### Financial Table in PowerPoint

Create as a **native PowerPoint table** (editable) with **clean, borderless IB styling**:

**Table setup — CRITICAL for proper fit:**
1. Disable all default table styling via XML: `tblPr.set('bandRow','0')`, `firstRow`, `lastRow`, `firstCol`, `lastCol`, `bandCol` all to `'0'`. Remove any `tblStyle` elements.
2. Clear ALL cell borders using XML (`a:noFill` on `lnL/lnR/lnT/lnB`)
3. Set very tight cell margins: `margin_top/bottom = Emu(3200)`, `margin_left/right = Emu(18000)`
4. Use fixed table shape height of **3.1"** — do NOT set explicit row heights (let PPT auto-distribute within the shape). Row heights in python-pptx are minimums and will cause overflow if set.
5. Use **7pt** Calibri font for all table cells and overview bullets

**Visual formatting:**
- Header row: BNP dark green (#00583D) background, white bold text, 1pt bottom border
- CAGR column header: medium green (#00915A) background
- Section labels (P&L, BS, KPIs): green italic (#00915A), thin gray bottom border (#CCCCCC, 0.5pt)
- Bold/subtotal rows: thin top+bottom borders (#AAAAAA, 0.5pt)
- Regular rows: very thin bottom border (#E0E0E0, 0.25pt)
- "n.m." values: gray italic
- Negative values: parentheses (no color change in PPT for cleanliness)
- Last column (CAGR): light green tint background (#E8F5E9) for real values only

See reference script `build_slide.py` for the `_clear_borders()`, `_add_border()`, `_fmt_text()` helper functions.

### Charts in PowerPoint

Generate charts using **matplotlib** and embed as images in the slide. Use the BNP Paribas green palette:
- `#00583D` (dark green — primary, header/footer)
- `#00915A` (BNP green — section titles, accents)
- `#40916C` (accent green)
- `#B7E4C7` (light green)
- `#E8F5E9` (background green)

**Pie charts** (shareholding, portfolio mix): include labels with percentages.
**Bar charts** (AuM evolution, growth): include value labels, CAGR annotation, event callouts.
**Org charts**: use python-pptx shapes (rectangles + connectors).
**Timelines**: use python-pptx shapes (line + text boxes).

### Summary Writing Style

Investment banking quality:
- **Sharp, concise** — no fluff, no buzzwords
- **Forward-looking** — explain both what the company IS and where it's GOING
- **Structured** — 4-6 bullet points: founding/history, business model, positioning, recent strategic moves, outlook
- Each bullet starts with a **bold date or topic marker** when relevant
- Use precise figures (founding year, AuM, employee count, market rank)

### Zoom Panel Selection

Choose 2 based on data availability and relevance:

| Zoom | Best For | Visualization |
|---|---|---|
| **AuM / Asset Evolution** | Wealth managers, asset managers | Bar chart with CAGR + event callouts |
| **Revenue / NBI Breakdown** | Diversified FIs | Pie chart or stacked bar |
| **Loans & Deposits Mix** | Retail/commercial banks | Two pie charts |
| **Geographic Exposure** | International groups | Pie chart |
| **Group Legal Structure** | Complex groups, subsidiaries | Org chart with ownership % |
| **Company Timeline** | Rich M&A history | Horizontal timeline |
| **Shareholding Structure** | Family-owned, PE-backed | Pie chart |
| **Branch Network** | Retail banks | Stylized map |

### Slide 2 — Mini-bandeau summary

A compact, single-screen executive card. Use it for email, mobile, cover-page embedding, quick share. Same 16:9 canvas, but everything lives inside a **single horizontal band (~2.0–2.2" tall)** vertically centered, with generous whitespace above and below.

Zones, left to right:

```
+-------------------------------------------------------------------------------------+
|  [LOGO]   | HQ           | Main stakeholder | Shareholding (micro | KPIs — last FY  |
|  Company  | Founded YYYY | CEO name/title   |  pie or text %)     | 6 boxes 2 rows  |
|  Country  | Employees    | Chair (opt.)     |                     |                 |
|           | Regulator    |                  | 2–3 bullets on      | NBI | Net inc.   |
|           |              |                  | group structure     | Loans | RoTE    |
|           |              |                  |                     | CET1% | AuM/dep.|
+-------------------------------------------------------------------------------------+
```

Sizing:
- Band top: ~1.8", band height: ~4.0" (leaves ~0.8" margin above, ~1.2" below).
- Company name + "key facts" header on top of the band.
- Footer bar only (no header bar) — keeps the slide airy.

KPI block — the **six last-FY KPIs** (no historical, no CAGR):

1. **NBI** (or Total revenue for insurers/AMs)
2. **Net income**
3. **Total loans** (or **AuM** for pure wealth managers / asset managers)
4. **RoTE** (or ROE if TBV not disclosed)
5. **CET1 ratio** (or **Solvency II ratio** for insurers)
6. **AuM** *or* **Customer deposits** — pick whichever is more relevant to the business model

Each KPI box:
- Big figure (20pt bold dark green)
- Small caption below (6.5pt gray) — e.g., "FY24 Net banking income"
- Light green tint background (`#E8F5E9`), no border, rounded if possible.

Structure bullets (3 max, 7pt):
- Legal form / group structure in one line
- Scope of consolidation (what's in, what's out)
- Most material recent event shaping today's perimeter

### Output

Save to: `profiles/[company-slug]/[company-slug]-profile.pptx`

After saving, **clean the PPTX** to remove binary cruft (printerSettings.bin from python-pptx default template) that can trigger VBA/add-in errors:
```python
clean_pptx(filepath)  # see build_slide.py for implementation
```

Open for review:
```bash
open profiles/[company-slug]/[company-slug]-profile.pptx
```

---

## Step 6: PDF export

Convert the cleaned PPTX to PDF using **LibreOffice headless** (installed on the dev environment):

```python
import subprocess, os
def pptx_to_pdf(pptx_path):
    out_dir = os.path.dirname(os.path.abspath(pptx_path))
    subprocess.run(
        ["libreoffice", "--headless", "--convert-to", "pdf",
         "--outdir", out_dir, pptx_path],
        check=True, timeout=120,
        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
    )
```

Output: `profiles/[company-slug]/[company-slug]-profile.pdf` alongside the PPTX.

The PDF is intended for portable viewing (iPad, email attachment, mobile preview). Always keep both formats — the PPTX stays the editable master.

---

## Step 7: Log

After generating, update `profiles/log.md`:

```markdown
| [Date] | [Company Name] | [Country] | [PPTX Path] | [Excel Path] | [URL if shared] | [Notes] |
```

If `profiles/log.md` doesn't exist, create it with the header row first.

---

## Output Folder Structure

Each profile produces a self-contained folder:

```
profiles/
├── log.md
└── [company-slug]/
    ├── [company-slug]-profile.pptx     # The 2-slide deck (editable master)
    ├── [company-slug]-profile.pdf      # PDF export (portable viewing)
    ├── [company-slug]-audit.xlsx       # Excel audit trail
    └── sources/                         # Downloaded source documents
        ├── annual-report-2024.pdf
        ├── pillar3-report-2024.pdf
        └── ...
```

---

## Additional Resources

- For institution-type-specific financial metrics: [financial-metrics.md](financial-metrics.md)
- For Excel formatting reference: [scripts/build_audit.py](scripts/build_audit.py)
- For PowerPoint layout reference: [scripts/build_slide.py](scripts/build_slide.py)
- For visual reference: see screenshots in `screenshots/` directory
