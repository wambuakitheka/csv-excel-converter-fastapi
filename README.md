# CSV and Excel Converter - FastAPI

A multi-page WambuLabs spreadsheet utility for converting
CSV and Excel files and inspecting spreadsheet contents.

## Application pages

- Dashboard
- CSV to Excel converter
- Excel to CSV converter
- Spreadsheet inspector
- Help and conversion guide

## Features

- CSV to XLSX conversion
- XLSX to CSV conversion
- Worksheet selection
- Comma, semicolon and tab delimiters
- Spreadsheet previews
- Downloadable conversion results
- Leading-zero preservation for CSV text
- Formula-like CSV export protection
- Responsive navigation and interface

## Installation

    python -m venv .venv
    .venv\Scripts\python.exe -m pip install -r requirements.txt

## Running

    .venv\Scripts\python.exe -m uvicorn app:app --host 127.0.0.1 --port 8001

Open http://127.0.0.1:8001.

## Project structure

- app.py: FastAPI pages and conversion endpoints
- services/converter.py: Spreadsheet processing
- templates/: Jinja2 page templates
- static/: Application stylesheet and JavaScript
- test_app.py: Automated tests

## Automated tests

    .venv\Scripts\python.exe -m unittest -v

## Limitations

Only UTF-8 CSV and XLSX are supported.

Uploads are limited to 5 MiB. Worksheets are limited to
10,000 rows, 100 columns and 250,000 cells.

CSV data is imported as text. Formula calculations, formatting,
charts and macros are not transferred during conversion.

Excel formula exports use cached results where available.
Formula-like text in CSV exports is prefixed with an apostrophe
to reduce formula injection risks.

The application is intended for local use. Public deployment
requires additional upload controls, authentication and
resource isolation.

## License

MIT - WambuLabs
