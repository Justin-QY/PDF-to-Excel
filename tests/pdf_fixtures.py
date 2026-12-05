"""Small, real PDF fixtures generated without private source documents."""

from io import BytesIO

from PIL import Image, ImageDraw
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
    image = Image.new("RGB", (480, 180), "white")
    painter = ImageDraw.Draw(image)
    for xx in (0, 160, 320, 479):
        painter.line((xx, 0, xx, 179), fill="black", width=2)
    for yy in (0, 60, 120, 179):
        painter.line((0, yy, 479, yy), fill="black", width=2)
    painter.text((12, 20), "Code", fill="black")
    painter.text((172, 20), "Item", fill="black")
    painter.text((332, 20), "Count", fill="black")
    image_bytes = BytesIO()
    image.save(image_bytes, format="PNG")
    image_bytes.seek(0)
    pdf.drawImage(ImageReader(image_bytes), 30, 300, width=480, height=180)


def save_one_table(path, rows, **options):
    pdf = new_pdf(path)
    draw_table(pdf, rows, **options)
    pdf.save()
