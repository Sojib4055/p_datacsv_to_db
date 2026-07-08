# Pulse Data 24

Utilities for converting Pulse 2024 Excel workbooks into database-ready CSV files and generating PostgreSQL database documentation.

## Project Contents

- `Pulse/` - source Pulse Excel workbooks.
- `scripts/import_pulse_xlsx.py` - streams the Excel workbooks into normalized CSV files.
- `scripts/generate_database_documentation.py` - generates Markdown and PDF documentation from exported database metadata.
- `build/` - generated CSV files, PostgreSQL data, logs, SQL files, and documentation. This folder is intentionally ignored by Git.
- `main.py` - currently empty placeholder.

## Requirements

- Python 3.10 or newer
- A local virtual environment is optional, but recommended
- PostgreSQL is needed only for loading/querying the generated data

The import script uses only Python standard-library modules.

## Input Files

Place the Pulse source workbooks in the `Pulse/` directory.

Expected workbook types:

- `File Type 1 - *.xlsx` - revenue/sales workbooks
- `File Type 2 - *.xlsx` - retail KPI workbook
- `Instruction File.xlsx` - reference workbook, not imported by the CSV script

Note: `Pulse/File Type 1 - PULSE_Retail_Sales_2024.xlsx` is ignored by Git because it is larger than GitHub's normal 100 MB file limit. Keep that file locally, or use Git LFS if it must be stored in the remote repository.

## Generate CSV Files

From the project root:

```bash
source .venv/bin/activate
python scripts/import_pulse_xlsx.py
```

Default output:

```text
build/csv/revenue_sales.csv
build/csv/retail_kpis.csv
build/csv/load_summary.csv
```

Optional arguments:

```bash
python scripts/import_pulse_xlsx.py --input-dir Pulse --out-dir build/csv --progress-every 100000
```

## Generate Database Documentation

The documentation script expects metadata CSV files to already exist in `build/docs/`.

Run:

```bash
python scripts/generate_database_documentation.py
```

Default output:

```text
build/docs/Pulse_Database_Documentation.md
build/docs/Pulse_Database_Documentation.pdf
```

## Git Notes

Generated files and local runtime files should stay out of Git:

```text
build/
__pycache__/
*.pyc
.~lock.*#
```

After creating or updating files, commit and push with:

```bash
git add README.md .gitignore main.py scripts Pulse
git commit -m "Add project README"
git push -u origin main
```

