"""export_figure 실제 PowerPoint 시험(ExportFigureLiveTests)이 쓰는 합성 PPT를 만든다. python-pptx·Pillow 필요.

    python BckPPT.Tests/make_export_figure_deck.py <폴더>     # <폴더>/figure-deck.pptx

1 표지 / 2 구성도(노트 있음) / 3 쪽 번호 자리표시자 / 4 이 PC 에 없는 글꼴 /
5 차트·잘린 그림·바깥 파일 링크·숨긴 도형 / 6 숨긴 쪽. 둘째 마스터·구역·댓글은 시험이 PowerPoint로 더한다.
"""
import copy
import sys
from pathlib import Path

from lxml import etree
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

MISSING_FONT = "BckPPT 없는 글꼴"


def set_font(run, name):
    rpr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea"):
        element = etree.SubElement(rpr, qn(tag))
        element.set("typeface", name)


def text_box(slide, text, left, top, width=400, height=40, font="맑은 고딕", size=20):
    box = slide.shapes.add_textbox(Pt(left), Pt(top), Pt(width), Pt(height))
    run = box.text_frame.paragraphs[0].add_run()
    run.text = text
    run.font.size = Pt(size)
    set_font(run, font)
    return box


def main(folder: Path):
    folder.mkdir(parents=True, exist_ok=True)
    picture = folder / "synthetic.png"
    image = Image.new("RGB", (800, 600), "#DDE8F5")
    draw = ImageDraw.Draw(image)
    for i in range(0, 800, 50):
        draw.line((i, 0, 800 - i, 600), fill="#3366AA", width=3)
    image.save(picture)

    deck = Presentation()
    deck.slide_width, deck.slide_height = Pt(960), Pt(540)
    blank = deck.slide_layouts[6]
    deck.core_properties.author = "합성 작성자"
    deck.core_properties.last_modified_by = "합성 작성자"
    deck.core_properties.title = "합성 문서"

    cover = deck.slides.add_slide(deck.slide_layouts[0])
    cover.shapes.title.text = "합성 표지 SECRET-COVER"

    figure = deck.slides.add_slide(blank)
    text_box(figure, "구성도 Server 연결", 40, 30, size=28)
    boxes = []
    for i, name in enumerate(("웹 Web", "API 서버", "DB")):
        box = figure.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Pt(80 + i * 290), Pt(220), Pt(200), Pt(90))
        box.fill.solid()
        box.fill.fore_color.rgb = RGBColor(0x1F, 0x4E + i * 30, 0x79)
        run = box.text_frame.paragraphs[0].add_run()
        run.text = name
        set_font(run, "맑은 고딕")
        boxes.append(box)
    for a, b in zip(boxes, boxes[1:]):
        line = figure.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, 0, 0, 0, 0)
        line.begin_connect(a, 3)
        line.end_connect(b, 1)
    figure.notes_slide.notes_text_frame.text = "SECRET-NOTE 발표자 노트"

    numbered = deck.slides.add_slide(blank)
    text_box(numbered, "쪽 번호가 있는 쪽", 40, 30)
    number = text_box(numbered, "3", 880, 490, 60, 30)
    paragraph = number.text_frame.paragraphs[0]._p
    run = paragraph.find(qn("a:r"))
    field = etree.Element(qn("a:fld"), id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}", type="slidenum")
    for child in run:
        field.append(copy.deepcopy(child))
    paragraph.replace(run, field)

    missing = deck.slides.add_slide(blank)
    text_box(missing, "없는 글꼴 Missing", 40, 30, font=MISSING_FONT)

    extras = deck.slides.add_slide(blank)
    data = CategoryChartData()
    data.categories = ["가", "나", "다"]
    data.add_series("합성 계열", (3, 5, 2))
    extras.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Pt(40), Pt(40), Pt(400), Pt(300), data)
    cropped = extras.shapes.add_picture(str(picture), Pt(500), Pt(40), Pt(300), Pt(225))
    cropped.crop_left = 0.25
    cropped.name = "잘린 그림"
    link = text_box(extras, "바깥 파일", 500, 300)
    link.text_frame.paragraphs[0].runs[0].hyperlink.address = "file:///C:/synthetic/secret-folder/원본자료.xlsx"
    hidden = text_box(extras, "SECRET-HIDDEN", 500, 400)
    hidden.name = "숨긴 상자"
    hidden._element.nvSpPr.cNvPr.set("hidden", "1")

    skipped = deck.slides.add_slide(blank)
    text_box(skipped, "숨긴 쪽", 40, 30)
    skipped._element.set("show", "0")

    deck.save(folder / "figure-deck.pptx")


if __name__ == "__main__":
    main(Path(sys.argv[1]))
