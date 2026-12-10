"""Build samples/design-demo.pptx, a deck with real masters, a theme, pictures, shapes,
a table, a chart, speaker notes, and PowerPoint sections, plus samples/scanned-page.pdf,
a PDF page that is only an image of text.

Needs python-pptx (pip install python-pptx). The site itself doesn't use Python.
"""

import io
from pathlib import Path

from lxml import etree
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

OUT = Path(__file__).resolve().parent.parent / "samples" / "design-demo.pptx"
SCAN_OUT = OUT.parent / "scanned-page.pdf"
FONT = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
FONT_BOLD = "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"
NAVY = RGBColor(0x14, 0x2B, 0x4C)
TEAL = RGBColor(0x1F, 0x8A, 0x70)
SUN = RGBColor(0xF2, 0xB1, 0x34)
CORAL = RGBColor(0xE4, 0x6F, 0x5A)
INK = RGBColor(0x22, 0x22, 0x22)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def picture(width, height, seed):
    img = Image.new("RGB", (width, height))
    draw = ImageDraw.Draw(img)
    for y in range(height):
        t = y / height
        draw.line([(0, y), (width, y)], fill=(int(20 + 40 * t), int(90 + 90 * t), int(140 + 60 * t)))
    for i in range(7):
        r = 40 + (i * 37 + seed * 11) % 90
        x = (i * 151 + seed * 53) % width
        y = (i * 97 + seed * 29) % height
        draw.ellipse([x - r, y - r, x + r, y + r], fill=(242, 177, 52) if i % 2 else (228, 111, 90))
    draw.polygon([(0, height), (width * 0.4, height * 0.55), (width * 0.75, height)], fill=(20, 43, 76))
    draw.polygon([(width * 0.35, height), (width * 0.7, height * 0.45), (width, height * 0.8), (width, height)], fill=(31, 138, 112))
    buf = io.BytesIO()
    img.save(buf, "PNG")
    buf.seek(0)
    return buf


def sign(width, height):
    """A photo-like poster whose words exist only as pixels."""
    img = Image.new("RGB", (width, height), (246, 240, 226))
    draw = ImageDraw.Draw(img)
    draw.rectangle([0, 0, width, 70], fill=(31, 138, 112))
    draw.rectangle([40, 120, width - 40, height - 60], outline=(20, 43, 76), width=6)
    draw.text((80, 170), "Practice a little", font=ImageFont.truetype(FONT_BOLD, 84), fill=(20, 43, 76))
    draw.text((80, 280), "every day", font=ImageFont.truetype(FONT_BOLD, 84), fill=(20, 43, 76))
    draw.text((80, 420), "Ten minutes is enough to start.", font=ImageFont.truetype(FONT, 44), fill=(60, 60, 60))
    buf = io.BytesIO()
    img.save(buf, "PNG")
    buf.seek(0)
    return buf


def scanned_page(path):
    """A letter-size page at 150 dpi with a heading and two columns, saved as an image-only PDF."""
    img = Image.new("L", (1275, 1650), 255)
    draw = ImageDraw.Draw(img)
    draw.text((120, 140), "Rehearsal checklist", font=ImageFont.truetype(FONT_BOLD, 64), fill=0)
    body = ImageFont.truetype(FONT, 34)
    left = ["Read the slides aloud", "once from start to end.", "Mark any line that", "sounds awkward."]
    right = ["Time each section", "and trim the longest.", "Finish with the notes", "for the closing slide."]
    for i, line in enumerate(left):
        draw.text((120, 330 + i * 52), line, font=body, fill=20)
    for i, line in enumerate(right):
        draw.text((700, 330 + i * 52), line, font=body, fill=20)
    img.save(path, "PDF", resolution=150)


def fill(shape, color, line=None):
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    if line is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = line


def text(shape, value, size, color=INK, bold=False, align=PP_ALIGN.CENTER):
    frame = shape.text_frame
    frame.clear()
    frame.word_wrap = True
    para = frame.paragraphs[0]
    para.alignment = align
    run = para.add_run()
    run.text = value
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    return frame


def notes(slide, value):
    slide.notes_slide.notes_text_frame.text = value


prs = Presentation()
stretch = Inches(13.333) / prs.slide_width
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
W, H = prs.slide_width, prs.slide_height
# The built-in template is 4:3, so widen its master and layout placeholders to match.
for master in prs.slide_masters:
    # Layouts first: one without its own position reads the master's, which must not be widened yet.
    for part in [*master.slide_layouts, master]:
        for shape in part.shapes:
            box = (shape.left, shape.top, shape.width, shape.height)
            if None in box:
                continue
            left, top, width, height = box
            shape.left, shape.top = Emu(int(left * stretch)), top
            shape.width, shape.height = Emu(int(width * stretch)), height

# 1. Title slide on a dark background
s = prs.slides.add_slide(prs.slide_layouts[0])
s.background.fill.solid()
s.background.fill.fore_color.rgb = NAVY
s.shapes.title.text = "Reading Slides Aloud"
s.placeholders[1].text = "A demo deck with pictures, shapes, a table, and a chart"
for ph in (s.shapes.title, s.placeholders[1]):
    for p in ph.text_frame.paragraphs:
        for r in p.runs:
            r.font.color.rgb = WHITE
band = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, H - Inches(0.6), W, Inches(0.6))
fill(band, SUN)
notes(s, "Welcome everyone. This deck shows how the reader draws real slides.")

# 2. Bullets with a picture
s = prs.slides.add_slide(prs.slide_layouts[1])
s.shapes.title.text = "Why hear your slides?"
body = s.placeholders[1]
body.left, body.top, body.width, body.height = Inches(0.7), Inches(1.6), Inches(6.4), Inches(5)
tf = body.text_frame
tf.text = "Rehearse a talk without reading off the screen"
for value, level in [
    ("Catch awkward wording by ear", 0),
    ("Hear speaker notes in order", 1),
    ("Follow along word by word", 0),
    ("The highlight moves with the voice", 1),
]:
    p = tf.add_paragraph()
    p.text = value
    p.level = level
s.shapes.add_picture(picture(900, 700, 1), Inches(7.6), Inches(1.6), Inches(5.1), Inches(4.0))
notes(s, "Point out the picture on the right and the two levels of bullets.")

# 3. Shapes and flow
s = prs.slides.add_slide(prs.slide_layouts[5])
s.shapes.title.text = "How it works"
steps = [("Open", TEAL), ("Draw", SUN), ("Speak", CORAL)]
for i, (label, color) in enumerate(steps):
    x = Inches(1.0 + i * 4.0)
    box = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, Inches(2.6), Inches(3.0), Inches(1.6))
    fill(box, color)
    text(box, label, 28, WHITE, bold=True)
    if i < len(steps) - 1:
        arrow = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, x + Inches(3.15), Inches(3.1), Inches(0.7), Inches(0.6))
        fill(arrow, NAVY)
dot = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(5.9), Inches(5.0), Inches(1.5), Inches(1.5))
fill(dot, NAVY)
text(dot, "Done", 18, WHITE, bold=True)
line = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(1.0), Inches(4.6), Inches(12.0), Inches(4.6))
line.line.color.rgb = RGBColor(0x99, 0x99, 0x99)
line.line.width = Pt(2)

# 4. Picture only (no text to read)
s = prs.slides.add_slide(prs.slide_layouts[6])
s.shapes.add_picture(picture(1600, 900, 4), 0, 0, W, H)

# 5. Table
s = prs.slides.add_slide(prs.slide_layouts[5])
s.shapes.title.text = "What gets read"
rows = [("Part", "Read aloud"), ("Titles and bullets", "Yes"), ("Tables", "Yes"), ("Speaker notes", "Yes, after the slide")]
table = s.shapes.add_table(len(rows), 2, Inches(2.2), Inches(2.0), Inches(9), Inches(3)).table
for r, (a, b) in enumerate(rows):
    table.cell(r, 0).text = a
    table.cell(r, 1).text = b

# 6. Chart
s = prs.slides.add_slide(prs.slide_layouts[5])
s.shapes.title.text = "Practice minutes per week"
data = CategoryChartData()
data.categories = ["Mon", "Tue", "Wed", "Thu", "Fri"]
data.add_series("Minutes", (20, 35, 30, 45, 25))
chart = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1.5), Inches(1.7), Inches(10.3), Inches(5.2), data).chart
chart.has_legend = False
chart.plots[0].series[0].format.fill.solid()
chart.plots[0].series[0].format.fill.fore_color.rgb = TEAL

# 7. Two columns whose shapes were added right to left, so file order isn't reading order
s = prs.slides.add_slide(prs.slide_layouts[5])
s.shapes.title.text = "Before and after"
for x, heading, detail in [
    (Inches(7.0), "After", "You hear the slides read back and fix what sounds off."),
    (Inches(0.9), "Before", "You read your slides silently and miss the clumsy parts."),
]:
    card = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, Inches(2.0), Inches(5.4), Inches(3.6))
    fill(card, RGBColor(0xEE, 0xF4, 0xF1))
    frame = text(card, heading, 30, NAVY, bold=True, align=PP_ALIGN.LEFT)
    p = frame.add_paragraph()
    r = p.add_run()
    r.text = detail
    r.font.size = Pt(20)
    r.font.color.rgb = INK

# 8. Words that are only in a picture
s = prs.slides.add_slide(prs.slide_layouts[5])
s.shapes.title.text = "A tip on the wall"
s.shapes.add_picture(sign(1200, 620), Inches(2.4), Inches(1.7), Inches(8.5), Inches(4.4))

# 9. Closing with a group
s = prs.slides.add_slide(prs.slide_layouts[6])
group = s.shapes.add_group_shape()
card = group.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(3.2), Inches(2.2), Inches(7), Inches(3))
fill(card, TEAL)
frame = text(card, "Thanks for listening", 40, WHITE, bold=True)
p = frame.add_paragraph()
p.alignment = PP_ALIGN.CENTER
r = p.add_run()
r.text = "Questions welcome"
r.font.size = Pt(22)
r.font.color.rgb = WHITE
badge = group.shapes.add_shape(MSO_SHAPE.OVAL, Inches(9.4), Inches(1.6), Inches(1.4), Inches(1.4))
fill(badge, SUN)
text(badge, "Q&A", 20, NAVY, bold=True)
notes(s, "End on time and invite questions.")

# PowerPoint sections
P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
pres = prs.part._element
ids = [el.get("id") for el in pres.find(qn("p:sldIdLst"))]
ext_lst = pres.find(qn("p:extLst"))
if ext_lst is None:
    ext_lst = etree.SubElement(pres, qn("p:extLst"))
ext = etree.SubElement(ext_lst, qn("p:ext"), uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}")
section_lst = etree.SubElement(ext, f"{{{P14}}}sectionLst", nsmap={"p14": P14})
for i, (name, idxs) in enumerate([("Introduction", [0, 1]), ("How it works", [2, 3, 4, 5, 6, 7]), ("Wrap up", [8])]):
    section = etree.SubElement(section_lst, f"{{{P14}}}section", name=name, id=f"{{0000000{i}-0000-0000-0000-000000000000}}")
    lst = etree.SubElement(section, f"{{{P14}}}sldIdLst")
    for idx in idxs:
        etree.SubElement(lst, f"{{{P14}}}sldId", id=ids[idx])

OUT.parent.mkdir(exist_ok=True)
prs.save(OUT)
print(f"Wrote {OUT}")
scanned_page(SCAN_OUT)
print(f"Wrote {SCAN_OUT}")
