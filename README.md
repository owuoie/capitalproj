# OWU Capital Projects Report Generator

Generates reports for Ohio Wesleyan University's classroom improvement and departmental capital project request process. Faculty submit improvement requests via a form; this tool normalizes the raw submissions, classifies them as capital projects or maintenance work tickets, and produces OWU-branded reports for planning and distribution.

Reports are produced by the Office of Institutional Effectiveness (OIE).

## What It Does

1. Reads raw CSV data from faculty classroom improvement submissions and departmental capital requests
2. Normalizes free-text submissions into structured, categorized items (hand-curated in the script)
3. Classifies each item as a **capital project**, **work ticket**, **safety item**, **duplicate**, or **excluded**
4. Generates 7 reports:
   - **PDF**: OWU-branded classroom improvement request summary with logo, page numbers, and OIE footer
   - **Markdown**: Same content as the PDF, formatted for easy sharing (e.g. Google Docs)
   - **HTML**: Standalone OWU-branded web page with Source Sans Pro font
   - **Classroom Capital Projects** (Excel): Items requiring capital funding
   - **Classroom Work Tickets** (Excel): Items routable to routine maintenance
   - **Departmental Capital Projects** (Excel): Department-submitted capital requests
   - **Departmental Work Tickets** (Excel): Department-submitted maintenance items

## Requirements

- Python 3
- [openpyxl](https://pypi.org/project/openpyxl/) — Excel file generation
- [ReportLab](https://pypi.org/project/reportlab/) — PDF generation

```bash
pip install openpyxl reportlab
```

## Usage

```bash
make reports    # generate all reports
make clean      # remove reports/ directory
```

Or directly: `python generate_reports.py`

Input CSVs are read from `data/` and reports are written to `reports/`.

## Project Structure

```
capitalproj/
  generate_reports.py    # Main script (data + logic + report generation)
  Makefile               # Build driver
  assets/
    owu-logo-red.png     # OWU logo for PDF cover page
  data/
    classroom-improvement-requests-spring-2026-*.csv   # Raw faculty submissions
    departmental-capital-requests-spring-2026.csv       # Departmental submissions
  reports/               # Generated output (PDF, Markdown, HTML, Excel)
```

## Semester Cycle

This tool is used each semester/year as part of the capital project planning cycle. Input CSVs and the normalized data within `generate_reports.py` are updated for each cycle. File names include the semester and date to track versions.
