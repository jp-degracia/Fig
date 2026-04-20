# Argenta — source documents

The following PDFs are used by this profile. They were not committed because
the dev sandbox has no egress to argenta.eu. Run the commands below once on
a machine with outbound internet to populate the folder.

```bash
cd profiles/argenta/sources
curl -L -A "Mozilla/5.0" -o argenta-bvg-annual-report-2024.pdf \
  "https://www.argenta.eu/content/dam/argenta/over-argenta/jaarverslagen/2024/argenta-bank-en-verzekeringsgroep-annual-report-2024.pdf"
curl -L -A "Mozilla/5.0" -o argenta-spaarbank-annual-report-2024.pdf \
  "https://www.argenta.eu/content/dam/argenta/over-argenta/jaarverslagen/2024/argenta-spaarbank-annual-report-2024.pdf"
curl -L -A "Mozilla/5.0" -o argenta-pillar3-2024.pdf \
  "https://www.argenta.eu/content/dam/argenta/over-argenta/jaarverslagen/2024/pillar-3-disclosures-2024.pdf"
curl -L -A "Mozilla/5.0" -o argenta-spaarbank-fy2024-results.pdf \
  "https://www.argenta.eu/content/dam/argenta-eu-site/financial-information/2025/argenta-spaarbank-financial-results-full-year-2024.pdf"
curl -L -A "Mozilla/5.0" -o argenta-strategy-press-release-mar2025.pdf \
  "https://www.argenta.eu/content/dam/argenta-eu-site/news-documents/2025/argenta-strategy-delivers-strong-results-in-2024.pdf"
curl -L -A "Mozilla/5.0" -o argenta-sp-credit-opinion-apr2025.pdf \
  "https://www.argenta.eu/content/dam/argenta-eu-site/news-documents/2025/RatingsDirect_Argenta_Apr-17-2025.pdf"
```
