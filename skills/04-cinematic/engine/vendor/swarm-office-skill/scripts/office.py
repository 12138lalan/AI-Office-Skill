"""Write editable OOXML without touching an open application or the system pointer."""

from io import BytesIO
from zipfile import ZipFile

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Pt as DPt, RGBColor as WordColor, Cm
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Font, PatternFill
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN, MSO_AUTO_SIZE
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Pt

from art import artwork
from plan import PALETTES, W, H
from photos import picture

FACE = "Microsoft YaHei"


def px(n):
    return Pt(n * 0.6)


def save_slides(model, path):
    ppt = Presentation()
    ppt.slide_width, ppt.slide_height = px(W), px(H)
    ppt.core_properties.author = "Swarm Office"
    ppt.core_properties.title = model["deck"]["slides"][0]["title"]
    align = {"left": PP_ALIGN.LEFT, "right": PP_ALIGN.RIGHT, "center": PP_ALIGN.CENTER}
    for spec in model["deck"]["slides"]:
        slide = ppt.slides.add_slide(ppt.slide_layouts[6])
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = RGBColor.from_string(spec["bg"][1:])
        for e in spec["elements"]:
            coords = list(map(px, e["rect"]))
            if e["type"] == "image":
                buf = BytesIO()
                if e.get("src"):
                    picture(e["src"], *e["rect"][2:], scale=2).save(buf, "JPEG", quality=90)
                else:
                    artwork(model["theme"], model["art"], *e["rect"][2:]).save(buf, "PNG")
                buf.seek(0)
                item = slide.shapes.add_picture(buf, *coords)
            elif e["type"] == "shape":
                item = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, *coords)
                item.line.fill.background()
                item.fill.solid()
                item.fill.fore_color.rgb = RGBColor.from_string(e["color"][1:])
                item.shadow.inherit = False
            else:
                item = slide.shapes.add_textbox(*coords)
                frame = item.text_frame
                frame.auto_size = MSO_AUTO_SIZE.NONE
                frame.margin_bottom = frame.margin_top = frame.margin_left = frame.margin_right = 0
                frame.vertical_anchor = MSO_ANCHOR.MIDDLE
                frame.word_wrap = False
                for num, line in enumerate(e["lines"]):
                    p = frame.paragraphs[0] if not num else frame.add_paragraph()
                    p.line_spacing = px(e["size"] * 1.29)
                    p.space_before = p.space_after = Pt(0)
                    p.alignment = align[e["align"]]
                    run = p.add_run()
                    run.text = line
                    run.font.name = FACE
                    run.font.size = px(e["size"])
                    run.font.bold = e["bold"]
                    run.font.color.rgb = RGBColor.from_string(e["color"][1:])
                    ea = OxmlElement("a:ea")
                    ea.set("typeface", FACE)
                    run._r.get_or_add_rPr().append(ea)
            item.name = e["name"]
    ppt.save(path)


def save_report(model, path):
    word = Document()
    word.core_properties.author = "Swarm Office"
    word.core_properties.title = model["report"]["content"][0]["text"]
    ink, blue, _, _, muted = PALETTES[model["theme"]]
    sec = word.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(2.35)
    sec.top_margin = sec.bottom_margin = Cm(2.15)
    for name, size, color in [
        ("Normal", 11, ink),
        ("Heading 1", 26, ink),
        ("Heading 2", 16, blue),
        ("List Bullet", 11, ink),
        ("Header", 9, muted),
        ("Footer", 9, muted),
    ]:
        sty = word.styles[name]
        sty.font.name, sty.font.size = FACE, DPt(size)
        sty.font.color.rgb = WordColor.from_string(color[1:])
        fonts = sty.element.get_or_add_rPr().rFonts
        for key in list(fonts.attrib):
            if "theme" in key.lower():
                del fonts.attrib[key]
        fonts.set(qn("w:eastAsia"), FACE)
        sty.paragraph_format.line_spacing = 1.24
        sty.paragraph_format.space_after = DPt(6)
    sec.header.paragraphs[0].text = model["deck"]["slides"][0]["elements"][1]["text"]
    sec.footer.paragraphs[0].text = word.core_properties.title
    for block in model["report"]["content"]:
        kind = block["type"]
        if kind == "heading":
            word.add_heading(block["text"], level=block["level"])
        elif kind == "paragraph":
            word.add_paragraph(block["text"])
        elif kind == "list":
            for line in block["items"]:
                word.add_paragraph(line, style="List Bullet")
        elif kind == "table":
            table = word.add_table(rows=block["rows"], cols=block["cols"])
            table.style = "Light Shading Accent 1"
            for row, cells in zip(table.rows, block["data"]):
                for cell, value in zip(row.cells, cells):
                    cell.text = str(value)
    word.save(path)


def save_data(model, path):
    book = Workbook()
    book.remove(book.active)
    book.properties.creator = "Swarm Office"
    ink, blue, light, paper, muted = PALETTES[model["theme"]]
    for data in model["book"]["sheets"]:
        sheet = book.create_sheet(data["name"])
        sheet.column_dimensions["A"].width = 26
        sheet.column_dimensions["B"].width = 22
        sheet.freeze_panes = "A2"
        sheet.sheet_view.showGridLines = False
        for address, entry in data["cells"].items():
            cell = sheet[address]
            cell.value = entry["value"]
            if isinstance(cell.value, str):
                cell.data_type = "s"  # Literal user input, even if it starts with '='.
            head = cell.row == 1
            cell.font = Font(name=FACE, bold=head, color="FFFFFF" if head else ink[1:], size=11)
            cell.fill = PatternFill(
                "solid", fgColor=blue[1:] if head else paper[1:] if cell.row % 2 == 0 else "FFFFFF"
            )
            sheet.row_dimensions[cell.row].height = 26
        chart = BarChart()
        chart.type = "col"
        chart.title = data["title"]
        chart.legend = None
        chart.add_data(
            Reference(sheet, min_col=2, min_row=1, max_row=sheet.max_row), titles_from_data=True
        )
        chart.set_categories(Reference(sheet, min_col=1, min_row=2, max_row=sheet.max_row))
        chart.series[0].graphicalProperties.solidFill = blue[1:]
        chart.y_axis.scaling.min = 0
        sheet.add_chart(chart, "D2")
    book.save(path)


def export_office(model, out):
    files = {"slides.pptx": save_slides, "report.docx": save_report}
    if model["book"].get("sheets"):
        files["data.xlsx"] = save_data
    for filename, save in files.items():
        save(model, out / filename)
        with ZipFile(out / filename) as archive:
            if archive.testzip():
                raise ValueError(f"Corrupt export {filename}")
