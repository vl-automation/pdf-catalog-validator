"""Check structured fastener schedules against a local price list."""

import argparse
import csv
import re
from collections import Counter
from decimal import Decimal
from io import BytesIO
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from pypdf import PdfReader

HEADER = ["SKU", "Product", "Size", "Pcs/pack", "USD/pack"]
CODES = ["PRODUCT", "SIZE", "PACK", "PRICE"]
PATTERNS = [r".+", r".+", r"[1-9][0-9]{0,8}", r"(?:0|[1-9][0-9]{0,8})\.[0-9]{2}"]


def valid(i, value):
    return bool(re.fullmatch(PATTERNS[i], value)) and (i != 3 or Decimal(value) > 0)


def catalog(path):
    result = {}
    with path.open(encoding="utf-8-sig", newline="") as stream:
        reader = csv.reader(stream, strict=True)
        if next(reader, None) != ["sku", "product", "size", "pack", "usd"]:
            raise ValueError("Invalid catalog header")
        for row in reader:
            if len(row) != 5:
                raise ValueError("Invalid catalog row")
            sku, *spec = [v.strip() for v in row]
            if (
                not sku
                or sku in result
                or not all(valid(i, v) for i, v in enumerate(spec))
            ):
                raise ValueError(f"Invalid or duplicate catalog item {sku}")
            result[sku] = spec
    if not result:
        raise ValueError("Empty catalog")
    return result


def extract(path):
    if path.suffix.lower() == ".pdf":
        pages = [p.extract_text() for p in PdfReader(path).pages]
    elif path.suffix.lower() == ".txt":
        pages = [path.read_text(encoding="utf-8-sig")]
    else:
        raise ValueError("Use .txt or .pdf")
    rows = []
    for page in pages:
        start = len(rows)
        found = False
        for raw in page.splitlines():
            line = " ".join(raw.split())
            if not line:
                continue
            parts = [v.strip() for v in line.split("|")]
            if parts == HEADER:
                found = True
                continue
            if re.fullmatch(
                r"SYNTHETIC DATA / PROCUREMENT \+ [0-9]+|Fastener schedule|Units per pack / Prices in USD per pack( [0-9]+ of [0-9]+)?|[0-9]+ of [0-9]+",
                line,
            ):
                continue
            if not found:
                raise ValueError("Expected schedule header before data")
            rows.append(parts)
        if not found or len(rows) == start:
            raise ValueError("Missing schedule or text layer")
    if not rows:
        raise ValueError("No items")
    return rows


def check(rows, items):
    counts = Counter(r[0] for r in rows)
    for n, row in enumerate(rows, 1):
        sku = row[0]
        if len(row) != 5:
            yield [n, sku, "MALFORMED", "5 fields", " | ".join(row), None, None, None]
            continue
        issues = []
        expected = []
        if counts[sku] > 1:
            issues.append("DUPLICATE")
        if sku not in items:
            issues.append("UNKNOWN_SKU")
        values = row[1:]
        for i, v in enumerate(values):
            good = valid(i, v)
            if not good:
                issues.append("INVALID_" + CODES[i])
            if sku in items:
                ref = items[sku][i]
                if not good or v != ref:
                    expected.append(ref)
                    if good:
                        issues.append(CODES[i])
            if good and i >= 2:
                values[i] = int(v) if i == 2 else Decimal(v)
        yield [n, sku, ", ".join(issues) or "OK", " / ".join(expected) or None, *values]


def report(source, price_list, destination):
    if destination.suffix.lower() != ".xlsx":
        raise ValueError("Output must be .xlsx")
    records = list(check(extract(source), catalog(price_list)))
    exceptions = [r for r in records if r[2] != "OK"]
    wb = Workbook()
    wb.remove(wb.active)
    sheets = {"Results": records, "Exceptions": exceptions}
    for name, data in sheets.items():
        ws = wb.create_sheet(name)
        ws.sheet_view.showGridLines = False
        ws.freeze_panes = "C5"
        ws.merge_cells("A2:H2")
        ws["A2"] = (
            f"{name}    /    {source.name}    /    {len(records)} rows    /    {len(exceptions)} flagged"
        )
        ws["A2"].font = Font(name="Calibri", bold=True, size=14, color="102F47")
        ws.row_dimensions[2].height = 26
        ws.append([])
        ws.append(["Line", "SKU", "Check", "Catalog correction", *HEADER[1:]])
        for record in data:
            ws.append(record)
        for col, width in zip("ABCDEFGH", [10, 16, 34, 26, 26, 16, 16, 16]):
            ws.column_dimensions[col].width = width
        for idx, line in enumerate(ws.iter_rows(min_row=4), 4):
            ws.row_dimensions[idx].height = 25
            for c in line:
                if isinstance(c.value, str):
                    c.data_type = "s"
                bg = "102F47" if idx == 4 else ("EFF5F8" if idx % 2 else "FFFFFF")
                if idx > 4 and c.column == 3:
                    bg = "DAF3E9" if c.value == "OK" else "FFE6CB"
                if idx > 4:
                    c.alignment = Alignment(wrap_text=True, vertical="center")
                    if len(str(c.value)) > 25:
                        ws.row_dimensions[idx].height = 55
                c.fill = PatternFill("solid", fgColor=bg)
                c.font = Font(
                    name="Calibri",
                    size=10,
                    bold=idx == 4 or c.column == 3,
                    color="FFFFFF" if idx == 4 else "102F47",
                )
                if idx > 4 and c.column == 8:
                    c.number_format = "0.00"
        ws.auto_filter.ref = f"A4:H{ws.max_row}"
    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    saved = load_workbook(buf)
    for name, data in sheets.items():
        actual = list(saved[name].iter_rows(min_row=5, values_only=True))
        expected = [
            tuple(
                float(v) if isinstance(v, Decimal) else None if v == "" else v
                for v in r
            )
            for r in data
        ]
        if actual != expected:
            raise ValueError("Workbook readback mismatch")
    destination.write_bytes(buf.getvalue())
    return len(records), len(exceptions)


if __name__ == "__main__":
    cli = argparse.ArgumentParser(description=__doc__)
    for arg in ("source", "catalog", "output"):
        cli.add_argument(arg, type=Path)
    args = cli.parse_args()
    total, flagged = report(args.source, args.catalog, args.output)
    print(f"{total} rows, {flagged} flagged")
