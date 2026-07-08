#!/usr/bin/env python3
"""Generate Markdown and PDF documentation for the Pulse PostgreSQL database."""

from __future__ import annotations

import csv
import textwrap
from collections import defaultdict
from datetime import datetime
from pathlib import Path


DOCS_DIR = Path("build/docs")
MARKDOWN_PATH = DOCS_DIR / "Pulse_Database_Documentation.md"
PDF_PATH = DOCS_DIR / "Pulse_Database_Documentation.pdf"


def read_csv(name: str) -> list[dict[str, str]]:
    with (DOCS_DIR / name).open(newline="", encoding="utf-8") as handle:
        return list(csv.DictReader(handle))


def fmt_int(value: str | int) -> str:
    return f"{int(value):,}"


def clean_regclass(value: str) -> str:
    value = value.replace('pulse."', "").replace('"', "")
    value = value.replace("pulse.", "")
    return value


def markdown_table(headers: list[str], rows: list[list[str]]) -> list[str]:
    lines = [
        "| " + " | ".join(headers) + " |",
        "| " + " | ".join(["---"] * len(headers)) + " |",
    ]
    for row in rows:
        lines.append("| " + " | ".join(str(cell).replace("\n", " ") for cell in row) + " |")
    return lines


def build_markdown() -> str:
    summary = read_csv("database_summary.csv")[0]
    table_counts = read_csv("table_counts.csv")
    columns = read_csv("columns.csv")
    primary_keys = read_csv("primary_keys.csv")
    foreign_keys = read_csv("foreign_keys.csv")
    constraint_counts = read_csv("constraint_counts.csv")
    dim_channel = read_csv("dim_channel.csv")
    calendar_summary = read_csv("calendar_summary.csv")[0]

    counts = {row["table_name"]: int(row["row_count"]) for row in table_counts}
    source_tables = [name for name in counts if name.startswith("PULSE_")]
    dimension_tables = [name for name in counts if name.startswith("DIM_")]

    columns_by_table: dict[str, list[dict[str, str]]] = defaultdict(list)
    for row in columns:
        columns_by_table[row["table_name"]].append(row)

    fks_by_source: dict[str, list[dict[str, str]]] = defaultdict(list)
    for row in foreign_keys:
        fks_by_source[clean_regclass(row["source_table"])].append(row)

    pks_by_table = {
        clean_regclass(row["table_name"]): row["key_columns"]
        for row in primary_keys
    }

    fk_count = sum(1 for row in foreign_keys)
    pk_count = sum(1 for row in primary_keys)

    lines: list[str] = []
    add = lines.append

    add("# Pulse Data 24 PostgreSQL Database Documentation")
    add("")
    add(f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    add("")

    add("## 1. Executive Summary")
    add("")
    add("This database is a local PostgreSQL relational database built from the Pulse Excel workbooks.")
    add("Each source `.xlsx` workbook has its own PostgreSQL table in schema `pulse`, and relationship/dimension tables were added so DBeaver can show real primary-key and foreign-key relationships.")
    add("")
    add("- Database engine: PostgreSQL")
    add(f"- PostgreSQL version: {summary['postgres_version']}")
    add(f"- Database name: `{summary['database_name']}`")
    add("- Main schema: `pulse`")
    add(f"- Database user: `{summary['database_user']}`")
    add("- DBeaver host: `127.0.0.1`")
    add("- DBeaver port: `55432`")
    add("- Password: blank / empty")
    add("- Local data directory: `build/pgdata`")
    add("- PostgreSQL log file: `build/pg.log`")
    add(f"- Time zone: `{summary['timezone']}`")
    add("")
    add("Current schema contents:")
    add(f"- Source workbook tables: `{len(source_tables)}`")
    add(f"- Relationship/dimension tables: `{len(dimension_tables)}`")
    add(f"- Primary keys: `{pk_count}`")
    add(f"- Foreign keys: `{fk_count}`")
    add("")

    add("## 2. How The Database Is Connected")
    add("")
    add("The database is not opened by selecting files in DBeaver. DBeaver connects to the running PostgreSQL server.")
    add("")
    add("Connection settings:")
    add("")
    add("```text")
    add("Host: 127.0.0.1")
    add("Port: 55432")
    add("Database: pulse_data_24")
    add("Username: windows")
    add("Password: leave blank")
    add("Schema: pulse")
    add("```")
    add("")
    add("Start command:")
    add("")
    add("```bash")
    add('cd /home/windows/Downloads/Pulse_Data_24')
    add('/usr/lib/postgresql/18/bin/pg_ctl -D build/pgdata -l build/pg.log -o "-c listen_addresses=127.0.0.1 -p 55432 -k /tmp" start')
    add("```")
    add("")
    add("Stop command:")
    add("")
    add("```bash")
    add("/usr/lib/postgresql/18/bin/pg_ctl -D build/pgdata -m fast stop")
    add("```")
    add("")

    add("## 3. Source Workbook Tables")
    add("")
    add("These are the tables created directly from the `.xlsx` files. Table names match the useful workbook names without the file-type prefix and `.xlsx` extension.")
    add("")
    source_rows = [[name, fmt_int(counts[name])] for name in sorted(source_tables)]
    lines.extend(markdown_table(["Table", "Rows"], source_rows))
    add("")

    add("## 4. Relationship And Dimension Tables")
    add("")
    add("These tables make the database relational. They contain unique values extracted from the workbook tables, and all source workbook tables reference them through foreign keys.")
    add("")
    dimension_rows = [
        [name, fmt_int(counts[name]), pks_by_table.get(name, "")]
        for name in sorted(dimension_tables)
    ]
    lines.extend(markdown_table(["Dimension Table", "Rows", "Primary Key"], dimension_rows))
    add("")

    add("## 5. File Type 1 Revenue Tables")
    add("")
    add("The File Type 1 tables contain day-wise, store-wise, article-wise revenue data. The instruction workbook defines these business fields:")
    add("")
    file_type_1_columns = [
        "CHANNELNAME",
        "F_YEAR",
        "MONTH_NAME",
        "WEEK_NO",
        "SALES_DATE",
        "STORE_CODE",
        "STORE_NAME",
        "DM_CODE",
        "DM_NAME",
        "ART_CODE",
        "ART_GROUP_NAME",
        "CAT_CODE",
        "ART_CAT_NAME",
        "SUB_CAT_CODE",
        "ART_SUBCAT_NAME",
        "SALES_PAIR",
        "NETSALESTO",
    ]
    add("```text")
    for column in file_type_1_columns:
        add(column)
    add("```")
    add("")
    add("Note: `PULSE_Retail_Sales_2024` does not have `STORE_NAME` because that column is not present in the retail Excel workbook. The other File Type 1 tables do have `STORE_NAME`.")
    add("")

    add("## 6. File Type 2 KPI Table")
    add("")
    add("`PULSE_Retail_KPI_2024_Final` contains retail store KPI data. According to the instruction workbook, its first fields are mapped from File Type 1:")
    add("")
    kpi_columns = [row["column_name"] for row in columns_by_table["PULSE_Retail_KPI_2024_Final"]]
    add("```text")
    for column in kpi_columns:
        add(column)
    add("```")
    add("")
    add("The KPI table stores daily retail metrics such as footfall, conversion rate, items per transaction, average selling price, and target.")
    add("")

    add("## 7. Relationship Model")
    add("")
    add("PostgreSQL and DBeaver show relationship lines only when tables have real primary keys and foreign keys. The source Excel tables contain repeated transaction rows, so they do not naturally have a single unique primary key. For that reason, the design uses dimension tables as relationship anchors.")
    add("")
    add("Main relationships:")
    add("")
    add("- Every File Type 1 table links to `DIM_Channel` by `CHANNELNAME`.")
    add("- Every File Type 1 table links to `DIM_Calendar` by `SALES_DATE`.")
    add("- Every File Type 1 table links to `DIM_Store` by `STORE_CODE`.")
    add("- Every File Type 1 table links to `DIM_District_Manager` by `DM_CODE`.")
    add("- Every File Type 1 table links to `DIM_Article` by `ART_CODE`.")
    add("- The KPI table links to `DIM_Channel`, `DIM_Calendar`, `DIM_Store`, and `DIM_District_Manager`.")
    add("- Retail sales and retail KPI are connected through `DIM_Retail_Business_Day`.")
    add("")
    add("The retail business-day relationship uses:")
    add("")
    add("```text")
    add("CHANNELNAME")
    add("STORE_CODE")
    add("F_YEAR")
    add("WEEK_NO")
    add("SALES_DATE / BUSINESS_DATE")
    add("```")
    add("")
    add("This is the correct relationship pattern because retail sales has many article rows per store per day, while KPI has one KPI row per store per day.")
    add("")

    add("## 8. Channel Mapping From Instruction File")
    add("")
    channel_rows = [
        [row["CHANNELNAME"], row["CHANNEL"], row["SUB_CHANNEL"]]
        for row in dim_channel
    ]
    lines.extend(markdown_table(["CHANNELNAME", "CHANNEL", "SUB_CHANNEL"], channel_rows))
    add("")

    add("## 9. Calendar Coverage")
    add("")
    add(f"The calendar dimension contains `{fmt_int(calendar_summary['days'])}` dates.")
    add(f"- Minimum date: `{calendar_summary['min_date']}`")
    add(f"- Maximum date: `{calendar_summary['max_date']}`")
    add("")

    add("## 10. Primary Keys")
    add("")
    pk_rows = [
        [clean_regclass(row["table_name"]), row["constraint_name"], row["key_columns"]]
        for row in primary_keys
    ]
    lines.extend(markdown_table(["Table", "Constraint", "Columns"], pk_rows))
    add("")

    add("## 11. Foreign Key Summary")
    add("")
    fk_summary_rows = [
        [source, str(len(rows))]
        for source, rows in sorted(fks_by_source.items())
    ]
    lines.extend(markdown_table(["Source Table", "Foreign Keys"], fk_summary_rows))
    add("")

    add("## 12. Full Foreign Key List")
    add("")
    full_fk_rows = [
        [
            clean_regclass(row["source_table"]),
            row["source_columns"],
            clean_regclass(row["target_table"]),
            row["target_columns"],
        ]
        for row in foreign_keys
    ]
    lines.extend(markdown_table(["Source Table", "Source Columns", "Target Table", "Target Columns"], full_fk_rows))
    add("")

    add("## 13. Column Definitions")
    add("")
    add("Column names are kept in the original Excel-style uppercase format so they are easy to compare with the workbooks.")
    add("")
    for table_name in sorted(counts):
        add(f"### {table_name}")
        add("")
        rows = [
            [
                row["ordinal_position"],
                row["column_name"],
                row["data_type"],
                row["is_nullable"],
            ]
            for row in columns_by_table[table_name]
        ]
        lines.extend(markdown_table(["#", "Column", "Type", "Nullable"], rows))
        add("")

    add("## 14. Useful SQL Queries")
    add("")
    add("List all Pulse tables:")
    add("")
    add("```sql")
    add("SELECT table_name")
    add("FROM information_schema.tables")
    add("WHERE table_schema = 'pulse'")
    add("ORDER BY table_name;")
    add("```")
    add("")
    add("View sample data:")
    add("")
    add("```sql")
    add('SELECT * FROM pulse."PULSE_Brand_TO_2024" LIMIT 100;')
    add('SELECT * FROM pulse."PULSE_Retail_Sales_2024" LIMIT 100;')
    add('SELECT * FROM pulse."PULSE_Retail_KPI_2024_Final" LIMIT 100;')
    add("```")
    add("")
    add("Check row counts:")
    add("")
    add("```sql")
    add('SELECT count(*) FROM pulse."PULSE_Retail_Sales_2024";')
    add('SELECT count(*) FROM pulse."PULSE_Retail_KPI_2024_Final";')
    add("```")
    add("")
    add("Join retail sales with KPI through business-day fields:")
    add("")
    add("```sql")
    add('SELECT r."STORE_CODE", r."SALES_DATE", sum(r."SALES_PAIR") AS sales_pair,')
    add('       sum(r."NETSALESTO") AS net_sales, max(k."TARGET") AS target')
    add('FROM pulse."PULSE_Retail_Sales_2024" r')
    add('LEFT JOIN pulse."PULSE_Retail_KPI_2024_Final" k')
    add('  ON k."CHANNELNAME" = r."CHANNELNAME"')
    add(' AND k."STORE_CODE" = r."STORE_CODE"')
    add(' AND k."F_YEAR" = r."F_YEAR"')
    add(' AND k."WEEK_NO" = r."WEEK_NO"')
    add(' AND k."BUSINESS_DATE" = r."SALES_DATE"')
    add('GROUP BY r."STORE_CODE", r."SALES_DATE"')
    add('ORDER BY r."SALES_DATE", r."STORE_CODE"')
    add('LIMIT 100;')
    add("```")
    add("")

    add("## 15. Build And Maintenance Files")
    add("")
    add("Important files in this project:")
    add("")
    add("- `scripts/import_pulse_xlsx.py`: streams Excel workbooks into normalized CSV files.")
    add("- `build/sql/01_schema.sql`: first normalized schema.")
    add("- `build/sql/02_load.sql`: CSV bulk load script.")
    add("- `build/sql/04_rebuild_one_table_per_xlsx.sql`: rebuilds the database as one table per workbook.")
    add("- `build/sql/05_relationships.sql`: creates dimension tables and foreign-key relationships.")
    add("- `build/docs/export_database_metadata.sql`: exports metadata used by this document.")
    add("- `build/docs/Pulse_Database_Documentation.pdf`: this PDF document.")
    add("- `build/docs/Pulse_Database_Documentation.md`: editable Markdown source for this PDF.")
    add("")

    add("## 16. Design Notes")
    add("")
    add("- The database is relational PostgreSQL, not a file-based spreadsheet database.")
    add("- Source workbook tables preserve original business columns and original table separation.")
    add("- Date columns were converted from Excel serial numbers into PostgreSQL `date` values.")
    add("- Numeric sales and KPI measures were loaded as PostgreSQL `numeric` values.")
    add("- Relationship tables were added because transaction tables contain repeated rows and cannot safely be used as lookup tables.")
    add("- The DBeaver diagram should be opened on schema `pulse` to see the relationship graph.")
    add("")

    return "\n".join(lines) + "\n"


def pdf_escape(text: str) -> str:
    return (
        text.replace("\\", "\\\\")
        .replace("(", "\\(")
        .replace(")", "\\)")
    )


class SimplePDF:
    def __init__(self) -> None:
        self.width = 792
        self.height = 612
        self.margin_x = 42
        self.margin_top = 42
        self.margin_bottom = 34
        self.pages: list[list[tuple[str, int, str]]] = [[]]
        self.y = self.height - self.margin_top

    def new_page(self) -> None:
        self.pages.append([])
        self.y = self.height - self.margin_top

    def add_line(self, text: str, font: str = "F1", size: int = 9, leading: int = 12) -> None:
        if self.y < self.margin_bottom + leading:
            self.new_page()
        self.pages[-1].append((font, size, text))
        self.y -= leading

    def add_blank(self, leading: int = 8) -> None:
        if self.y < self.margin_bottom + leading:
            self.new_page()
        self.y -= leading

    def render_lines(self, markdown: str) -> None:
        in_code = False
        for raw in markdown.splitlines():
            line = raw.rstrip()

            if line.startswith("```"):
                in_code = not in_code
                self.add_blank(4)
                continue

            if not line:
                self.add_blank()
                continue

            if line.startswith("# "):
                self.add_line(line[2:], "F2", 18, 24)
                self.add_blank(4)
                continue

            if line.startswith("## "):
                self.add_blank(5)
                self.add_line(line[3:], "F2", 13, 18)
                continue

            if line.startswith("### "):
                self.add_blank(4)
                self.add_line(line[4:], "F2", 10, 14)
                continue

            font = "F3" if in_code or line.startswith("|") else "F1"
            size = 7 if line.startswith("|") else 8 if in_code else 9
            width = 132 if font == "F3" and size == 7 else 116 if font == "F3" else 112
            for wrapped in textwrap.wrap(line, width=width, replace_whitespace=False, drop_whitespace=False) or [""]:
                self.add_line(wrapped, font, size, 10 if size <= 8 else 12)

    def write(self, path: Path) -> None:
        objects: list[bytes] = []

        def obj(data: str | bytes) -> int:
            if isinstance(data, str):
                data = data.encode("latin-1", "replace")
            objects.append(data)
            return len(objects)

        catalog_id = obj("<< /Type /Catalog /Pages 2 0 R >>")
        pages_placeholder_id = obj(b"")
        font_regular_id = obj("<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>")
        font_bold_id = obj("<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >>")
        font_mono_id = obj("<< /Type /Font /Subtype /Type1 /BaseFont /Courier >>")

        page_ids: list[int] = []
        for page_number, lines in enumerate(self.pages, start=1):
            commands: list[str] = []
            y = self.height - self.margin_top
            commands.append("BT /F2 8 Tf 42 590 Td (Pulse Data 24 Database Documentation) Tj ET")
            commands.append(f"BT /F1 8 Tf 730 20 Td (Page {page_number}) Tj ET")
            for font, size, text in lines:
                commands.append(f"BT /{font} {size} Tf {self.margin_x} {y} Td ({pdf_escape(text)}) Tj ET")
                y -= 10 if size <= 8 else 12 if size <= 10 else 18
            stream = "\n".join(commands).encode("latin-1", "replace")
            content_id = obj(
                b"<< /Length " + str(len(stream)).encode("ascii") + b" >>\nstream\n" + stream + b"\nendstream"
            )
            page_id = obj(
                f"<< /Type /Page /Parent {pages_placeholder_id} 0 R /MediaBox [0 0 {self.width} {self.height}] "
                f"/Resources << /Font << /F1 {font_regular_id} 0 R /F2 {font_bold_id} 0 R /F3 {font_mono_id} 0 R >> >> "
                f"/Contents {content_id} 0 R >>"
            )
            page_ids.append(page_id)

        kids = " ".join(f"{page_id} 0 R" for page_id in page_ids)
        objects[pages_placeholder_id - 1] = f"<< /Type /Pages /Kids [{kids}] /Count {len(page_ids)} >>".encode("latin-1")
        assert catalog_id == 1

        output = bytearray(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
        offsets = [0]
        for index, data in enumerate(objects, start=1):
            offsets.append(len(output))
            output.extend(f"{index} 0 obj\n".encode("ascii"))
            output.extend(data)
            output.extend(b"\nendobj\n")

        xref_offset = len(output)
        output.extend(f"xref\n0 {len(objects) + 1}\n".encode("ascii"))
        output.extend(b"0000000000 65535 f \n")
        for offset in offsets[1:]:
            output.extend(f"{offset:010d} 00000 n \n".encode("ascii"))
        output.extend(
            f"trailer\n<< /Size {len(objects) + 1} /Root 1 0 R >>\nstartxref\n{xref_offset}\n%%EOF\n".encode("ascii")
        )
        path.write_bytes(output)


def main() -> int:
    DOCS_DIR.mkdir(parents=True, exist_ok=True)
    markdown = build_markdown()
    MARKDOWN_PATH.write_text(markdown, encoding="utf-8")

    pdf = SimplePDF()
    pdf.render_lines(markdown)
    pdf.write(PDF_PATH)

    print(MARKDOWN_PATH)
    print(PDF_PATH)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
