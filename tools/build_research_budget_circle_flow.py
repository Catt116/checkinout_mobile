#!/usr/bin/env python3
"""Create an editable PowerPoint circular flow chart for research funds."""

from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt


OUT = Path("/workspace/presentations/科研資金跨年度循環_circle_flow_chart.pptx")

TEAL = "005088"
TEAL_DARK = "1A616F"
TEAL_MID = "3E7C8C"
BLUE_PALE = "EDF5F6"
ORANGE = "E58A3D"
ORANGE_PALE = "FDF1E3"
GREEN = "2F7A3A"
GREEN_PALE = "EAFCF1"
RED = "B5514B"
RED_PALE = "FBEAEA"
INK = "24333B"
MUTED = "667681"
WHITE = "FFFFFF"
LINE = "C2D4D8"
FONT = "Microsoft JhengHei"
FONT_TITLE = "標楷體"


def rgb(value: str) -> RGBColor:
    return RGBColor.from_string(value)


def no_line(shape) -> None:
    shape.line.fill.background()


def fill(shape, color: str) -> None:
    shape.fill.solid()
    shape.fill.fore_color.rgb = rgb(color)


def text(
    shape,
    value: str,
    *,
    size: float,
    color: str = INK,
    bold: bool = False,
    font: str = FONT,
    align: PP_ALIGN = PP_ALIGN.CENTER,
    valign: MSO_ANCHOR = MSO_ANCHOR.MIDDLE,
    margin: float = 0.05,
) -> None:
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(margin)
    tf.margin_right = Inches(margin)
    tf.margin_top = Inches(margin)
    tf.margin_bottom = Inches(margin)
    tf.vertical_anchor = valign
    p = tf.paragraphs[0]
    p.alignment = align
    p.space_after = Pt(0)
    p.line_spacing = 0.92
    run = p.add_run()
    run.text = value
    run.font.name = font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = rgb(color)


def add_text(slide, x, y, w, h, value, **kwargs):
    shape = slide.shapes.add_textbox(
        Inches(x), Inches(y), Inches(w), Inches(h)
    )
    text(shape, value, **kwargs)
    return shape


def add_box(slide, x, y, w, h, color, line_color, radius=True):
    kind = (
        MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE
        if radius
        else MSO_AUTO_SHAPE_TYPE.RECTANGLE
    )
    shape = slide.shapes.add_shape(
        kind, Inches(x), Inches(y), Inches(w), Inches(h)
    )
    fill(shape, color)
    shape.line.color.rgb = rgb(line_color)
    shape.line.width = Pt(1.2)
    return shape


def add_node(slide, x, y, w, h, number, heading, body, accent, pale):
    card = add_box(slide, x, y, w, h, pale, accent)
    badge = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.OVAL,
        Inches(x + 0.16),
        Inches(y + 0.17),
        Inches(0.52),
        Inches(0.52),
    )
    fill(badge, accent)
    no_line(badge)
    text(badge, number, size=11, color=WHITE, bold=True, margin=0)
    add_text(
        slide,
        x + 0.78,
        y + 0.13,
        w - 0.95,
        0.38,
        heading,
        size=17,
        color=accent,
        bold=True,
        font=FONT_TITLE,
        align=PP_ALIGN.LEFT,
    )
    add_text(
        slide,
        x + 0.2,
        y + 0.62,
        w - 0.4,
        h - 0.72,
        body,
        size=13,
        color=INK,
        font=FONT_TITLE,
        align=PP_ALIGN.CENTER,
    )


def add_arrow(slide, x, y, rotation, color):
    arrow = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.CHEVRON,
        Inches(x),
        Inches(y),
        Inches(0.68),
        Inches(0.42),
    )
    fill(arrow, color)
    no_line(arrow)
    arrow.rotation = rotation
    return arrow


def build() -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    stripe = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.RECTANGLE,
        Inches(0.5),
        Inches(0.25),
        Inches(0.08),
        Inches(0.58),
    )
    fill(stripe, TEAL)
    no_line(stripe)
    add_text(
        slide,
        0.72,
        0.18,
        11.9,
        0.62,
        "科研資金跨年度循環與年度預算處理",
        size=29,
        color=TEAL,
        bold=True,
        font=FONT_TITLE,
        align=PP_ALIGN.LEFT,
    )
    add_text(
        slide,
        0.75,
        0.79,
        11.85,
        0.38,
        "以「上年度結餘」串連科研收入、科研開支與未來年度需要",
        size=15,
        color=MUTED,
        font=FONT_TITLE,
    )

    # Four editable process cards arranged around a circular path.
    add_node(
        slide,
        4.35,
        1.23,
        4.63,
        1.08,
        "01",
        "收支時點錯配",
        "科研資金收入與科研開支未必在同一年度發生",
        TEAL_MID,
        BLUE_PALE,
    )
    add_node(
        slide,
        9.25,
        2.78,
        3.48,
        1.48,
        "02",
        "年末形成結餘",
        "每年年末形成科研結餘",
        ORANGE,
        ORANGE_PALE,
    )
    add_node(
        slide,
        4.35,
        5.08,
        4.63,
        1.08,
        "03",
        "結餘向後滾存",
        "留待下一年度或更後年度使用",
        GREEN,
        GREEN_PALE,
    )
    add_node(
        slide,
        0.6,
        2.78,
        3.48,
        1.48,
        "04",
        "滾動編製預算",
        "在年度預算框架下持續估算、銜接與修正",
        RED,
        RED_PALE,
    )

    add_arrow(slide, 8.72, 2.3, 45, "9CBCC2")
    add_arrow(slide, 8.73, 4.53, 135, "D7AB76")
    add_arrow(slide, 3.9, 4.78, 225, "91B99A")
    add_arrow(slide, 3.9, 2.28, 315, "C79692")

    center = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.OVAL,
        Inches(4.72),
        Inches(2.55),
        Inches(3.9),
        Inches(2.35),
    )
    fill(center, WHITE)
    center.line.color.rgb = rgb(TEAL_DARK)
    center.line.width = Pt(2.2)
    text(
        center,
        "年度預算不能單純按\n「當年收入／當年開支」理解",
        size=22,
        color=TEAL_DARK,
        bold=True,
        font=FONT_TITLE,
        margin=0.22,
    )

    formula = add_box(
        slide, 0.82, 6.46, 11.69, 0.64, "F2F7F7", LINE
    )
    text(
        formula,
        "持續處理：上年度結餘  ＋  本年度收入  ＋  本年度開支  ＋  未來年度需求",
        size=18,
        color=TEAL_DARK,
        bold=True,
        font=FONT_TITLE,
        margin=0.03,
    )
    add_text(
        slide,
        12.55,
        7.15,
        0.3,
        0.18,
        "1",
        size=9,
        color="8A979E",
        align=PP_ALIGN.RIGHT,
        margin=0,
    )

    OUT.parent.mkdir(parents=True, exist_ok=True)
    prs.save(OUT)


if __name__ == "__main__":
    build()
