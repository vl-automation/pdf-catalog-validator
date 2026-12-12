"""Rebuild the selectable-text sample PDFs from the two text fixtures."""

from pathlib import Path

from reportlab.pdfgen.canvas import Canvas

for number in ("01", "02"):
    base = Path("samples") / number
    lines = base.with_suffix(".txt").read_text(encoding="utf8").splitlines()
    pdf = Canvas(str(base.with_suffix(".pdf")), pagesize=(600, 400), invariant=True)
    pdf.setProducer("PDF Catalog Validator")
    pdf.setTitle("Fastener schedule " + number)
    pdf.setFillColorRGB(0.06, 0.18, 0.28)
    pdf.rect(0, 310, 600, 90, fill=1, stroke=0)
    pdf.setFillColorRGB(0.5, 0.9, 0.82)
    pdf.setFont("Helvetica-Bold", 10)
    pdf.drawString(30, 370, "SYNTHETIC DATA   /   PROCUREMENT     +     " + number)
    pdf.setFillColorRGB(1, 1, 1)
    pdf.setFont("Helvetica-Bold", 23)
    pdf.drawString(30, 333, "Fastener schedule")
    for i, line in enumerate(lines):
        y = 279 - i * 35
        pdf.setFillColorRGB(
            *(
                (0.83, 0.94, 0.93)
                if not i
                else (0.94, 0.96, 0.98)
                if i % 2
                else (1, 1, 1)
            )
        )
        pdf.rect(30, y - 10, 540, 35, fill=1, stroke=0)
        pdf.setFillColorRGB(0.06, 0.18, 0.28)
        pdf.setFont("Courier-Bold" if not i else "Courier", 12)
        fields = line.split(" | ")
        pdf.drawString(
            42,
            y,
            " | ".join(f"{v:<{w}}" for v, w in zip(fields, [7, 13, 8, 8, 8])).rstrip(),
        )
    pdf.setFont("Helvetica", 10)
    pdf.drawString(30, 21, "Units per pack     /     Prices in USD per pack")
    pdf.drawRightString(570, 21, "1 of 1")
    pdf.save()
