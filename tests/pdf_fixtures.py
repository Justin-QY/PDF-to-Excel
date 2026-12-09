"""Small, real PDF fixtures generated without private source documents."""

from io import BytesIO

from PIL import Image, ImageDraw, ImageFont
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from reportlab.pdfgen import canvas
from reportlab.lib.utils import ImageReader


FONT = "STSong-Light"
if FONT not in pdfmetrics.getRegisteredFontNames():
    pdfmetrics.registerFont(UnicodeCIDFont(FONT))


def new_pdf(path, size=(840, 650)):
    return canvas.Canvas(str(path), pagesize=size, pageCompression=0)


def draw_table(pdf, rows, x=30, top=560, widths=None, height=28,
               borders=True, rectangles=False, font_size=9):
    """Draw columns at fixed coordinates; line borders differ from the old template."""
    widths = widths or [130] * len(rows[0])
    xs = [x]
    for width in widths:
        xs.append(xs[-1] + width)
    bottom = top - height * len(rows)
    if borders and not rectangles:
        for xx in xs:
            pdf.line(xx, top, xx, bottom)
        for index in range(len(rows) + 1):
            yy = top - height * index
            pdf.line(x, yy, xs[-1], yy)
    pdf.setFont(FONT, font_size)
    for row_index, row in enumerate(rows):
        for col_index, value in enumerate(row):
            if borders and rectangles:
                pdf.rect(xs[col_index], top - (row_index + 1) * height,
                         widths[col_index], height, fill=0, stroke=1)
            if value is not None:
                for line_index, line in enumerate(str(value).split("\n")):
                    pdf.drawString(xs[col_index] + 5,
                                   top - row_index * height - 17 - 11 * line_index,
                                   line)


def draw_scan(pdf):
    """A raster-only table, with no hidden text layer."""
    image = Image.new("RGB", (800, 380), "white")
    painter = ImageDraw.Draw(image)
    for xx in (0, 267, 534, 799):
        painter.line((xx, 50, xx, 379), fill="black", width=3)
    for yy in (50, 157, 264, 379):
        painter.line((0, yy, 799, yy), fill="black", width=3)
    try:
        font = ImageFont.truetype("DejaVuSans.ttf", 34)
    except OSError:
        font = ImageFont.load_default(size=34)
    painter.text((245, 6), "Scanned Items", fill="black", font=font)
    painter.text((18, 82), "Code", fill="black", font=font)
    painter.text((285, 82), "Item", fill="black", font=font)
    painter.text((552, 82), "Count", fill="black", font=font)
    painter.text((18, 189), "001", fill="black", font=font)
    painter.text((285, 189), "Tea", fill="black", font=font)
    painter.text((552, 189), "2", fill="black", font=font)
    image_bytes = BytesIO()
    image.save(image_bytes, format="PNG")
    image_bytes.seek(0)
    pdf.drawImage(ImageReader(image_bytes), 20, 20, width=800, height=380)


def save_one_table(path, rows, **options):
    pdf = new_pdf(path)
    draw_table(pdf, rows, **options)
    pdf.save()
