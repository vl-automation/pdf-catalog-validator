# Fastener schedule checker

Compare a pipe-delimited fastener schedule with a synthetic price list on Windows.
All processing runs locally. No credentials, cloud services or model downloads are needed.

[Explore the interactive demo](https://vl-automation.github.io/pdf-catalog-validator/) — compare six PDF lines with catalog values and Excel results.

![PDF schedule and Excel results showing one match and five exceptions for price, pack size, dimensions, unknown SKU and invalid price](docs/preview.png)

## Run

From this directory, install once with Python 3.13 and uv using
`uv sync --locked --python 3.13`. This step needs a populated cache or network access.
The prepared environment can run directly offline.

```powershell
New-Item -ItemType Directory -Force out
.\.venv\Scripts\python.exe demo_c.py samples/01.pdf samples/catalog.csv out/01.xlsx
.\.venv\Scripts\python.exe demo_c.py samples/02.pdf samples/catalog.csv out/02.xlsx
.\.venv\Scripts\python.exe demo_c.py samples/02.txt samples/catalog.csv out/text.xlsx
uv run --offline --locked pytest -q
uv run --offline --locked ruff check .
uv run --offline --locked ruff format --check .
```

The output path is replaced on success. Run `uv run --offline --locked python make_samples.py`
only to rebuild the two PDFs from the text fixtures.

## Input contract

Use the header and five fields shown in samples/01.txt. Each page needs a header
and at least one data row. Use UTF-8 text or selectable PDF text with one record
per line. Scans, wrapped records and arbitrary supplier layouts are outside this demo.
The parser recognizes the supplied page furniture and collapses whitespace.

SKU is an exact, case-sensitive key. Never substitute a similar part. Product and
size must match the catalog. Pack is a positive integer. Price is positive USD per
pack with a decimal point and exactly two decimal places. Duplicate catalog keys
stop processing. Repeated input keys are flagged. Only submitted rows are checked.
A missing catalog item in the schedule is not an error.

## Independent review

Before opening the reports or tests/expected.csv, compare both schedules to
samples/catalog.csv manually. Record each item in source order, including every
failed field. Check the PDF and TXT versions separately.

Results lists every submitted line. Exceptions repeats flagged lines only.
Line numbers count data rows from one. Catalog correction gives reference values
in field order for mismatches. Unknown keys have no suggested replacement.
Malformed lines retain the source text in Product. The checker reopens the
serialized workbook and compares both sheets to its records before writing.

The hand-written tests/expected.csv is used only by pytest. It covers a clean
schedule and a reordered batch with a one-cent change, a different pack, a size
belonging to another SKU, an unknown key and a letter O in a price.
