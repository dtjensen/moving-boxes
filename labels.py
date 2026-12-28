"""Avery 5163 (2in x 4in, 10 per US Letter sheet) label PDF."""
import qrcode
from reportlab.lib.pagesizes import letter
from reportlab.lib.units import inch, mm
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase.pdfmetrics import stringWidth
from reportlab.pdfgen import canvas

W, H = 4 * inch, 2 * inch
LEFT, TOP, PITCH_X, PITCH_Y = 0.15625 * inch, 0.5 * inch, 4.1875 * inch, 2 * inch


def fit(c, text, x, y, width, size, font="Helvetica-Bold"):
    while size > 7 and stringWidth(text, font, size) > width:
        size -= 0.5
    c.setFont(font, size)
    c.drawString(x, y, text)


def qr_image(url):
    q = qrcode.QRCode(error_correction=qrcode.constants.ERROR_CORRECT_Q, border=2, box_size=10)
    q.add_data(url)
    q.make(fit=True)
    return ImageReader(q.make_image().get_image().convert("RGB"))


def draw(c, x, y, box, url):
    n = f"{box['box']:03d}"
    side = 1.72 * inch
    c.drawImage(qr_image(f"{url}?b={n}"), x + 0.1 * inch, y + (H - side) / 2, side, side)
    tx, tw = x + 1.95 * inch, W - 2.07 * inch
    c.setFont("Helvetica", 10)
    c.drawString(tx, y + H - 0.3 * inch, "BOX")
    fit(c, n, tx, y + H - 0.82 * inch, tw, 40)
    if box["room"]:
        fit(c, box["room"], tx, y + 0.84 * inch, tw, 17)
    else:
        c.setFont("Helvetica", 10)
        c.drawString(tx, y + 0.86 * inch, "Room:")
        c.line(tx + 0.45 * inch, y + 0.85 * inch, tx + tw, y + 0.85 * inch)
    flags = [name for key, name in (("openFirst", "OPEN FIRST"), ("fragile", "FRAGILE"), ("heavy", "HEAVY"))
             if box.get(key)]
    if flags:
        fit(c, "  •  ".join(flags), tx, y + 0.64 * inch, tw, 11)
    elif not box["destination"]:  # not packed yet: tick by hand
        for i, name in enumerate(("Open first", "Fragile", "Heavy")):
            bx = tx + (0, 0.82, 1.45)[i] * inch
            c.rect(bx, y + 0.62 * inch, 0.11 * inch, 0.11 * inch)
            c.setFont("Helvetica", 7.5)
            c.drawString(bx + 0.14 * inch, y + 0.64 * inch, name)
    if box["destination"]:
        c.rect(tx, y + 0.2 * inch, tw, 0.36 * inch, fill=1, stroke=0)
        c.setFillGray(1)
        fit(c, box["destination"].upper(), tx + 0.08 * inch, y + 0.31 * inch, tw - 0.16 * inch, 15)
        c.setFillGray(0)
    else:  # tick by hand
        for i, name in enumerate(("Storage", "Temp Housing")):
            bx = tx + i * 0.8 * inch
            c.rect(bx, y + 0.3 * inch, 0.13 * inch, 0.13 * inch)
            c.setFont("Helvetica", 7.5)
            c.drawString(bx + 0.17 * inch, y + 0.32 * inch, name)


def make_pdf(path, jobs, url, start=1, dx=0.0, dy=0.0, outline=False):
    c = canvas.Canvas(str(path), pagesize=letter)
    pos, sheets = start - 1, 1
    for box in jobs:
        if pos == 10:
            c.showPage()
            pos, sheets = 0, sheets + 1
        row, col = divmod(pos, 2)
        x = LEFT + col * PITCH_X + dx * mm
        y = letter[1] - TOP - (row + 1) * PITCH_Y - dy * mm
        if outline:
            c.rect(x, y, W, H)
        draw(c, x, y, box, url)
        pos += 1
    c.save()
    return sheets, (pos + 1 if pos < 10 else None)
