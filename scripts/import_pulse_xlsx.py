#!/usr/bin/env python3
"""Stream Pulse XLSX files into normalized CSV files for PostgreSQL COPY."""

from __future__ import annotations

import argparse
import csv
import re
import sys
import xml.etree.ElementTree as ET
from datetime import date, timedelta
from decimal import Decimal, InvalidOperation
from pathlib import Path
from zipfile import ZipFile


MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

MAIN = f"{{{MAIN_NS}}}"
REL = f"{{{REL_NS}}}"
PKG_REL = f"{{{PKG_REL_NS}}}"

ROW_TAG = MAIN + "row"
CELL_TAG = MAIN + "c"
VALUE_TAG = MAIN + "v"
TEXT_TAG = MAIN + "t"
SI_TAG = MAIN + "si"

NUMERIC_RE = re.compile(r"^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$")

REVENUE_COLUMNS = [
    "source_file",
    "source_sheet",
    "source_row",
    "channel_name",
    "fiscal_year",
    "month_name",
    "week_no",
    "sales_date",
    "store_code",
    "store_name",
    "dm_code",
    "dm_name",
    "art_code",
    "art_group_name",
    "cat_code",
    "art_cat_name",
    "sub_cat_code",
    "art_subcat_name",
    "sales_pair",
    "net_sales_to",
]

KPI_COLUMNS = [
    "source_file",
    "source_sheet",
    "source_row",
    "channel_name",
    "store_code",
    "store_name",
    "fiscal_year",
    "month_name",
    "week_no",
    "business_date",
    "store_code_1",
    "dm_code",
    "dm_name",
    "ffly",
    "ffty",
    "ly_cr",
    "ty_cr",
    "ipt_ly",
    "pt_ty",
    "asp_ft_ly",
    "asp_ft_ty",
    "target",
]

EXPECTED_REVENUE_HEADERS = {
    "CHANNELNAME",
    "F_YEAR",
    "MONTH_NAME",
    "WEEK_NO",
    "SALES_DATE",
    "STORE_CODE",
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
}

EXPECTED_KPI_HEADERS = {
    "CHANNELNAME",
    "STORE_CODE",
    "STORE_NAME",
    "F_YEAR",
    "MONTH_NAME",
    "WEEK_NO",
    "BUSINESS_DATE",
    "STORE_CODE_1",
    "DM_CODE",
    "DM_NAME",
    "FFLY",
    "FFTY",
    "LY_CR",
    "TY_CR",
    "IPT_LY",
    "PT_TY",
    "ASP_FT_LY",
    "ASP_FT_TY",
    "TARGET",
}


def col_to_index(col: str) -> int:
    value = 0
    for ch in col:
        value = value * 26 + (ord(ch.upper()) - 64)
    return value


def cell_column(cell_ref: str | None, fallback: int) -> int:
    if not cell_ref:
        return fallback
    match = re.match(r"([A-Z]+)\d+", cell_ref)
    if not match:
        return fallback
    return col_to_index(match.group(1))


def clean(value: object) -> str:
    return "" if value is None else str(value).strip()


def numeric(value: object) -> str:
    text = clean(value)
    if not text or text.startswith("#"):
        return ""
    return text if NUMERIC_RE.match(text) else ""


def integer(value: object) -> str:
    text = numeric(value)
    if not text:
        return ""
    try:
        return str(int(Decimal(text)))
    except (InvalidOperation, ValueError):
        return ""


def excel_date(value: object) -> str:
    text = clean(value)
    if not text:
        return ""
    if re.match(r"^\d{4}-\d{2}-\d{2}$", text):
        return text
    try:
        serial = int(Decimal(text))
    except (InvalidOperation, ValueError):
        return ""
    return (date(1899, 12, 30) + timedelta(days=serial)).isoformat()


def cell_text(cell: ET.Element, shared_strings: list[str]) -> str:
    cell_type = cell.attrib.get("t")
    if cell_type == "inlineStr":
        return "".join(text.text or "" for text in cell.iter(TEXT_TAG))

    raw = ""
    for child in cell:
        if child.tag == VALUE_TAG:
            raw = child.text or ""
            break

    if not raw:
        return ""
    if cell_type == "s":
        return shared_strings[int(raw)]
    if cell_type == "b":
        return "TRUE" if raw == "1" else "FALSE"
    return raw


def read_shared_strings(xlsx: ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in xlsx.namelist():
        return []

    strings: list[str] = []
    with xlsx.open("xl/sharedStrings.xml") as handle:
        for event, elem in ET.iterparse(handle, events=("end",)):
            if elem.tag == SI_TAG:
                strings.append("".join(text.text or "" for text in elem.iter(TEXT_TAG)))
                elem.clear()
    return strings


def workbook_sheets(xlsx: ZipFile) -> list[tuple[str, str]]:
    workbook = ET.fromstring(xlsx.read("xl/workbook.xml"))
    relationships = ET.fromstring(xlsx.read("xl/_rels/workbook.xml.rels"))
    targets = {
        rel.attrib["Id"]: rel.attrib["Target"]
        for rel in relationships.findall(PKG_REL + "Relationship")
    }

    sheets: list[tuple[str, str]] = []
    for sheet in workbook.findall(MAIN + "sheets/" + MAIN + "sheet"):
        rel_id = sheet.attrib[REL + "id"]
        target = targets[rel_id]
        if not target.startswith("xl/"):
            target = "xl/" + target.lstrip("/")
        sheets.append((sheet.attrib["name"], target))
    return sheets


def iter_rows(
    xlsx: ZipFile, sheet_path: str, shared_strings: list[str]
) -> tuple[int, list[str]]:
    with xlsx.open(sheet_path) as handle:
        for event, elem in ET.iterparse(handle, events=("end",)):
            if elem.tag != ROW_TAG:
                continue

            row_number = int(elem.attrib.get("r", "0") or 0)
            values: dict[int, str] = {}
            fallback_col = 1
            for cell in elem.findall(CELL_TAG):
                col = cell_column(cell.attrib.get("r"), fallback_col)
                values[col] = cell_text(cell, shared_strings)
                fallback_col = col + 1

            if values:
                max_col = max(values)
                row = [values.get(index, "") for index in range(1, max_col + 1)]
                yield row_number, row

            elem.clear()


def row_has_data(row: list[str]) -> bool:
    return any(clean(value) for value in row)


def header_map(row: list[str]) -> dict[str, int]:
    return {clean(value).upper(): index for index, value in enumerate(row) if clean(value)}


def get_field(row: list[str], header: dict[str, int], field: str) -> str:
    index = header.get(field)
    if index is None or index >= len(row):
        return ""
    return clean(row[index])


def validate_headers(path: Path, sheet_name: str, header: dict[str, int], expected: set[str]) -> None:
    missing = expected.difference(header)
    if missing:
        missing_text = ", ".join(sorted(missing))
        raise ValueError(f"{path.name} / {sheet_name}: missing required headers: {missing_text}")


def revenue_output_row(path: Path, sheet_name: str, row_number: int, row: list[str], header: dict[str, int]) -> list[str]:
    return [
        path.name,
        sheet_name,
        str(row_number),
        get_field(row, header, "CHANNELNAME"),
        integer(get_field(row, header, "F_YEAR")),
        get_field(row, header, "MONTH_NAME"),
        integer(get_field(row, header, "WEEK_NO")),
        excel_date(get_field(row, header, "SALES_DATE")),
        integer(get_field(row, header, "STORE_CODE")),
        get_field(row, header, "STORE_NAME"),
        integer(get_field(row, header, "DM_CODE")),
        get_field(row, header, "DM_NAME"),
        get_field(row, header, "ART_CODE"),
        get_field(row, header, "ART_GROUP_NAME"),
        get_field(row, header, "CAT_CODE"),
        get_field(row, header, "ART_CAT_NAME"),
        get_field(row, header, "SUB_CAT_CODE"),
        get_field(row, header, "ART_SUBCAT_NAME"),
        numeric(get_field(row, header, "SALES_PAIR")),
        numeric(get_field(row, header, "NETSALESTO")),
    ]


def kpi_output_row(path: Path, sheet_name: str, row_number: int, row: list[str], header: dict[str, int]) -> list[str]:
    return [
        path.name,
        sheet_name,
        str(row_number),
        get_field(row, header, "CHANNELNAME"),
        integer(get_field(row, header, "STORE_CODE")),
        get_field(row, header, "STORE_NAME"),
        integer(get_field(row, header, "F_YEAR")),
        get_field(row, header, "MONTH_NAME"),
        integer(get_field(row, header, "WEEK_NO")),
        excel_date(get_field(row, header, "BUSINESS_DATE")),
        integer(get_field(row, header, "STORE_CODE_1")),
        integer(get_field(row, header, "DM_CODE")),
        get_field(row, header, "DM_NAME"),
        numeric(get_field(row, header, "FFLY")),
        numeric(get_field(row, header, "FFTY")),
        numeric(get_field(row, header, "LY_CR")),
        numeric(get_field(row, header, "TY_CR")),
        numeric(get_field(row, header, "IPT_LY")),
        numeric(get_field(row, header, "PT_TY")),
        numeric(get_field(row, header, "ASP_FT_LY")),
        numeric(get_field(row, header, "ASP_FT_TY")),
        numeric(get_field(row, header, "TARGET")),
    ]


def process_workbook(
    path: Path,
    revenue_writer: csv.writer,
    kpi_writer: csv.writer,
    summary_writer: csv.writer,
    progress_every: int,
) -> tuple[int, int]:
    workbook_revenue_rows = 0
    workbook_kpi_rows = 0
    is_revenue = path.name.startswith("File Type 1")
    is_kpi = path.name.startswith("File Type 2")

    if not is_revenue and not is_kpi:
        return 0, 0

    print(f"Reading {path.name}", flush=True)
    with ZipFile(path) as xlsx:
        shared_strings = read_shared_strings(xlsx)
        for sheet_name, sheet_path in workbook_sheets(xlsx):
            header: dict[str, int] | None = None
            sheet_rows = 0

            for row_number, row in iter_rows(xlsx, sheet_path, shared_strings):
                if not row_has_data(row):
                    continue

                if header is None:
                    header = header_map(row)
                    if is_revenue:
                        validate_headers(path, sheet_name, header, EXPECTED_REVENUE_HEADERS)
                    else:
                        validate_headers(path, sheet_name, header, EXPECTED_KPI_HEADERS)
                    continue

                if is_revenue:
                    revenue_writer.writerow(revenue_output_row(path, sheet_name, row_number, row, header))
                    workbook_revenue_rows += 1
                else:
                    kpi_writer.writerow(kpi_output_row(path, sheet_name, row_number, row, header))
                    workbook_kpi_rows += 1

                sheet_rows += 1
                if progress_every and sheet_rows % progress_every == 0:
                    print(f"  {path.name} / {sheet_name}: {sheet_rows:,} rows", flush=True)

            summary_writer.writerow(
                [
                    path.name,
                    sheet_name,
                    "revenue_sales" if is_revenue else "retail_kpis",
                    sheet_rows,
                ]
            )
            print(f"  {sheet_name}: {sheet_rows:,} rows written", flush=True)

    return workbook_revenue_rows, workbook_kpi_rows


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input-dir", default="Pulse", type=Path)
    parser.add_argument("--out-dir", default="build/csv", type=Path)
    parser.add_argument("--progress-every", default=100_000, type=int)
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    args.out_dir.mkdir(parents=True, exist_ok=True)

    workbooks = sorted(path for path in args.input_dir.glob("*.xlsx") if path.name != "Instruction File.xlsx")
    if not workbooks:
        print(f"No XLSX files found in {args.input_dir}", file=sys.stderr)
        return 1

    revenue_path = args.out_dir / "revenue_sales.csv"
    kpi_path = args.out_dir / "retail_kpis.csv"
    summary_path = args.out_dir / "load_summary.csv"

    total_revenue = 0
    total_kpi = 0
    with (
        revenue_path.open("w", newline="", encoding="utf-8") as revenue_file,
        kpi_path.open("w", newline="", encoding="utf-8") as kpi_file,
        summary_path.open("w", newline="", encoding="utf-8") as summary_file,
    ):
        revenue_writer = csv.writer(revenue_file)
        kpi_writer = csv.writer(kpi_file)
        summary_writer = csv.writer(summary_file)

        revenue_writer.writerow(REVENUE_COLUMNS)
        kpi_writer.writerow(KPI_COLUMNS)
        summary_writer.writerow(["source_file", "source_sheet", "target_table", "rows_written"])

        for workbook in workbooks:
            revenue_rows, kpi_rows = process_workbook(
                workbook,
                revenue_writer,
                kpi_writer,
                summary_writer,
                args.progress_every,
            )
            total_revenue += revenue_rows
            total_kpi += kpi_rows

    print(f"Revenue rows: {total_revenue:,}", flush=True)
    print(f"KPI rows: {total_kpi:,}", flush=True)
    print(f"Wrote {revenue_path}", flush=True)
    print(f"Wrote {kpi_path}", flush=True)
    print(f"Wrote {summary_path}", flush=True)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
