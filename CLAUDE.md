# Capital Projects Report Generator

## Project Overview

This repo generates reports for OWU's capital project and classroom improvement request process. It reads raw CSV submissions from faculty, normalizes/categorizes them, classifies items as capital projects or work tickets, and outputs OWU-branded PDF, Markdown, HTML, and Excel reports. Reports are branded as from the Office of Institutional Effectiveness (OIE) at Ohio Wesleyan University.

## Key Files

- `generate_reports.py` — Single script containing all data, logic, and report generation (~3250 lines)
- `Makefile` — Build driver (`make reports`, `make clean`)
- `assets/owu-logo-red.png` — OWU logo used in the PDF cover page

## Data Flow

1. **Input**: CSV files in `data/` (faculty classroom submissions + departmental capital requests)
2. **Processing**: Hand-curated `NORMALIZED_ITEMS` (177 classroom items) and `DEPARTMENTAL_ITEMS` (48 items) embedded in the script classify each item as capital project, work ticket, safety item, duplicate, or excluded
3. **Output**: 7 reports in `reports/` — 1 PDF summary + 1 Markdown + 1 HTML + 4 Excel workbooks (classroom capital, classroom work tickets, departmental capital, departmental work tickets)

## Running

```bash
make reports    # or: python generate_reports.py
make clean      # remove reports/ directory
```

Requires: `openpyxl`, `reportlab`

## Structure of generate_reports.py

- **Lines 1-128**: Imports, paths, categories, building codes, OWU brand color constants
- **Lines 130-432**: `NORMALIZED_ITEMS` — 177 hand-curated classroom improvement items
- **Lines 434-454**: `DATA_QUALITY_NOTES` — notes for the PDF report
- **Lines 455-558**: Classification indices (excluded, work tickets, safety items)
- **Lines 560-1466**: `CAPITAL_PROJECTS` — 33 classroom capital project proposals
- **Lines 1468-1772**: `DEPARTMENTAL_ITEMS` + departmental classification indices
- **Lines 1774-2095**: `DEPARTMENTAL_CAPITAL_PROJECTS` — 11 departmental capital proposals
- **Lines 2097-2245**: Excel report generation functions
- **Lines 2249-2658**: PDF generation (OWU-branded, with logo, page numbers, footer)
- **Lines 2660-2789**: Markdown report generation
- **Lines 2790-3047**: HTML report generation (OWU-branded, Source Sans Pro)
- **Lines 3049-3198**: Capital project and work ticket Excel builders
- **Lines 3200-3253**: `main()` — orchestrates reading, classification, and report generation

## OWU Brand Colors

- Black: `#1E1E1E` — headings, body text
- Red: `#A71930` — primary accent (section headings, rules, logo)
- Red Bright: `#D52B1E` — secondary accent
- Gray: `#777777` — metadata, captions
- Gray Light: `#E9EAEA` — borders, backgrounds

## Categories

AV/Technology, Clocks, Furniture & Seating, Whiteboards & Boards, Blinds & Windows, Flooring & Carpet, HVAC, Ceiling/Walls/Paint, Plumbing & Water, Lighting & Electrical, Room Layout & Design, Security & Safety, Accessibility, Computers & Equipment, Other

## Buildings

HWCC (Hamilton-Williams), SCSC (Science Center), STUR (Sturges), CORN (Corns), SQ (Simpson Querry), EDG (Edgar), UNIV (University), MERR (Merrick), SANB (Sanborn Hall), CHAP (Chappelear Drama Center), ELL (Elliott)
