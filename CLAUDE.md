# Fig — Financial Institution Profile Generator

Project for producing investment-banking-style 1-pager profiles of financial institutions, used in M&A contexts. Each profile = **PowerPoint slide** (1-pager) + **Excel audit trail** with native formulas and sourced PDFs.

## Entry point

Run the skill:

```
/profile [company-name] [country]
```

Skill definition: `.claude/skills/profile/profile.md`. It orchestrates research → clarification → Excel → PPT → log.

## Layout

```
.claude/skills/profile/
  profile.md              # Skill workflow
  financial-metrics.md    # Metrics per institution type (bank, PB, insurer, AM, bancassurance)
  scripts/
    build_audit.py        # Reference — Excel formatting + formulas
    build_slide.py        # Reference — PPT layout + charts
profiles/
  log.md                  # Production log (append one row per profile)
  [company-slug]/
    [slug]-profile.pptx
    [slug]-audit.xlsx
    generate_[slug].py    # Per-company script, inherits patterns from scripts/
    sources/*.pdf         # Every cited source, downloaded
screenshots/               # Visual reference for the IB look
```

## Conventions

- **Slug**: lowercase, hyphenated (`credit-commercial-de-france` → `ccf` if short name exists).
- **Currency**: local (€m, £m, CHFm, $m). State units in table header.
- **Fiscal year**: use reported FYE. Flag if ≠ calendar year.
- **Scope changes** (M&A, merger year): flag in notes, mark CAGR as **n.m.** across the break.
- **Excel**: computed values MUST be native formulas (`=SUM(...)`, `=C5/C10`, `=(F5/C5)^(1/3)-1`). Raw sourced numbers only are hard-coded.
- **PPT**: 16:9, BNP Paribas green palette (`#00583D`, `#00915A`, `#E8F5E9`), 7pt Calibri in financial table, borderless IB styling.
- **Sources**: every PDF used must be in `profiles/[slug]/sources/`. The Sources sheet of the Excel lists URL + path + page refs.
- **Log**: after each profile, append a row to `profiles/log.md`.

## Dependencies

### Python

```
pip install -r requirements.txt
```

Packages: openpyxl, python-pptx, matplotlib, Pillow, numpy, lxml.

### LibreOffice (for PPTX → PDF)

- macOS:  `brew install --cask libreoffice`
- Debian: `apt install libreoffice-impress default-jre-headless`

Used by `build_slide.pptx_to_pdf()` to produce the portable PDF export.

## Reference profiles

- `profiles/ccf/` — CCF Group (France, retail/commercial bank, post-HSBC France scope change in 2024)
- `profiles/milleis/` — Milleis Banque (France, private bank / wealth manager, CDO merger 2023, LCL/CA pending H1 2026)

Both are regenerable end-to-end via their `generate_*.py` scripts.
