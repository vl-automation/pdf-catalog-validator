import csv
from pathlib import Path

import pytest
from openpyxl import load_workbook
from reportlab.pdfgen.canvas import Canvas

from demo_c import catalog, check, extract, report

ROOT = Path(__file__).resolve().parent
S = ROOT.parent / "samples"
CAT = S / "catalog.csv"


@pytest.mark.parametrize("doc", ["01", "02"])
@pytest.mark.parametrize("ext", ["pdf", "txt"])
def test_manual_reference(doc, ext, tmp_path):
    with (ROOT / "expected.csv").open(encoding="utf8") as f:
        target = [
            (int(n), sku, status, ref or None)
            for d, n, sku, status, ref in csv.reader(f)
            if d == doc
        ]
    out = tmp_path / "result.xlsx"
    assert report(S / f"{doc}.{ext}", CAT, out) == (6, 0 if doc == "01" else 5)
    book = load_workbook(out)
    rows = list(book["Results"].iter_rows(min_row=5, values_only=True))
    assert [r[:4] for r in rows] == target
    assert list(book["Exceptions"].iter_rows(min_row=5, values_only=True)) == [
        r for r in rows if r[2] != "OK"
    ]
    if doc == "02":
        assert [r[-1] for r in rows] == [6.8, 9.11, 7.5, 8.4, 4.2, "12.O5"]
        assert rows[2][-2] == 10
        assert rows[3][-3] == "M6x25"


def test_duplicate_catalog(tmp_path):
    p = tmp_path / "bad.csv"
    data = CAT.read_text().rstrip()
    p.write_text(data + "\n" + data.splitlines()[1])
    with pytest.raises(ValueError, match="duplicate"):
        catalog(p)


def test_duplicate_rows():
    row = extract(S / "01.txt")[0]
    assert [r[2] for r in check([row, row], catalog(CAT))] == ["DUPLICATE"] * 2


@pytest.mark.parametrize(
    "content", ["", "unstructured", "SKU | Product | Size | Pcs/pack | USD/pack"]
)
def test_reject_empty_or_unsupported(tmp_path, content):
    src = tmp_path / "in.txt"
    src.write_text(content)
    with pytest.raises(ValueError):
        report(src, CAT, tmp_path / "out.xlsx")


def test_bad_rows_preserved(tmp_path):
    src = tmp_path / "in.txt"
    src.write_text(
        (S / "01.txt").read_text().splitlines()[0]
        + "\n=1+1 | nut\nFX-101 | Wrong | M6 | 0 | -1"
    )
    out = tmp_path / "out.xlsx"
    report(src, CAT, out)
    sheet = load_workbook(out)["Exceptions"]
    assert sheet["B5"].data_type == "s"
    assert sheet["C5"].value == "MALFORMED"
    assert sheet["C6"].value == "PRODUCT, SIZE, INVALID_PACK, INVALID_PRICE"


def test_two_page_footers(tmp_path):
    src = tmp_path / "two.pdf"
    pdf = Canvas(str(src))
    header, first, second, *_ = (S / "01.txt").read_text().splitlines()
    for row, footer in [
        (first, "1 of 2"),
        (second, "Units per pack / Prices in USD per pack 2 of 2"),
    ]:
        pdf.drawString(40, 750, header)
        pdf.drawString(40, 720, row)
        pdf.drawString(40, 30, footer)
        pdf.showPage()
    pdf.save()
    out = tmp_path / "two.xlsx"
    assert report(src, CAT, out) == (2, 0)
    sheet = load_workbook(out)["Results"]
    assert [sheet["B5"].value, sheet["B6"].value] == ["FX-101", "FX-102"]


def test_leading_zero_price(tmp_path):
    src = tmp_path / "price.txt"
    src.write_text(
        "SKU | Product | Size | Pcs/pack | USD/pack\n"
        "FX-102 | Hex bolt | M6x25 | 50 | 09.10\n"
    )
    out = tmp_path / "price.xlsx"
    assert report(src, CAT, out) == (1, 1)
    book = load_workbook(out)
    for sheet in (book["Results"], book["Exceptions"]):
        assert sheet["C5"].value == "INVALID_PRICE"
        assert sheet["D5"].value == "9.10"
        assert sheet["H5"].value == "09.10"
        assert sheet["H5"].data_type == "s"
