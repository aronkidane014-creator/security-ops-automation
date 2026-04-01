# RST Security Risk Table Merger

[![Python Version](https://img.shields.io/badge/python-3.8+-blue.svg)](https://www.python.org/)
[![License](https://img.shields.io/badge/license-MIT-green.svg)](LICENSE)

Recursively scan a directory of Excel files for Security Risk Table (RST) sheets, normalize inconsistent headers, merge the data into one clean Excel output, and optionally sync the result to Airtable.

## Why this project exists

Security and compliance teams often receive risk tables from many different product groups, and those spreadsheets rarely line up perfectly. This tool reduces cleanup time by detecting RST worksheets, standardizing the schema, merging the records, and preparing the output for downstream analysis or Airtable sync.

## Features

- Recursively scans a source directory for `.xlsx` files
- Detects likely RST sheets by name
- Finds header rows even when workbook formatting varies
- Normalizes multiple column-name variants into one canonical schema
- Maps products to product types with a loose matching strategy
- Deduplicates and exports merged results to Excel
- Optionally syncs merged records to Airtable in batches

## Tech stack

- Python
- pandas
- openpyxl
- requests
- python-dotenv
- pytest

## Setup

```bash
pip install -r requirements.txt
```

## Usage

```bash
python all_rst.py
```

## Testing

```bash
pytest test_all_rst.py -v
```

## Configuration

Copy `.env.example` to `.env` and configure:

- `SRC_DIR`: Directory containing Excel files to process
- `OUT_DIR`: Output directory for merged results
- `OUTPUT_FILENAME`: Name of the merged Excel file
- `AIRTABLE_SYNC_ENABLED`: Set to 1 to enable Airtable sync
- `AIRTABLE_API_URL`, `AIRTABLE_API_KEY`: Airtable credentials

## Portfolio value

This project demonstrates:

- data pipeline design for messy business inputs
- schema normalization across inconsistent spreadsheets
- file-system automation and recursive ingestion
- optional API integration for operational workflows
