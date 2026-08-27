#!/usr/bin/env python3
"""Build the confirmed 13-slide external research budget presentation."""

from __future__ import annotations

import argparse
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE, MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt


W = 13.333
H = 7.5

TEAL = "005088"
TEAL_2 = "1A616F"
TEAL_3 = "3E7C8C"
TEAL_PALE = "E8F0F1"
TEAL_MIST = "F2F8F8"
GREEN = "2F7A3A"
GREEN_PALE = "EAFCF1"
MINT = "A3FFCD"
ORANGE = "E58A3D"
ORANGE_PALE = "FDF1E3"
RED = "B5514B"
RED_PALE = "FBEAEA"
INK = "24333B"
MUTED = "667681"
LINE = "CBD8DC"
WHITE = "FFFFFF"
SOFT = "F6F8F9"
NAVY = "1E2761"

FONT_TITLE = "標楷體"
FONT_BODY = "Microsoft JhengHei"


def rgb(value: str) -> RGBColor:
    return RGBColor.from_string(value)


def remove_shape(shape) -> None:
    element = shape._element
    element.getparent().remove(element)


def clear_slide(slide) -> None:
    for shape in list(slide.shapes):
        remove_shape(shape)


def set_fill(shape, color: str, transparency: int | None = None) -> None:
    shape.fill.solid()
    shape.fill.fore_color.rgb = rgb(color)
    if transparency is not None:
        shape.fill.transparency = transparency


def set_line(shape, color: str | None = None, width: float = 1.0) -> None:
    if color is None:
        shape.line.fill.background()
        return
    shape.line.color.rgb = rgb(color)
    shape.line.width = Pt(width)


def set_text(
    shape,
    text: str,
    *,
    size: float = 18,
    color: str = INK,
    bold: bool = False,
    font: str = FONT_BODY,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    valign: MSO_ANCHOR = MSO_ANCHOR.TOP,
    margin: float = 0.06,
    line_spacing: float = 1.0,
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
    p.line_spacing = line_spacing
    p.space_after = Pt(0)
    r = p.add_run()
    r.text = text
    r.font.name = font
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.color.rgb = rgb(color)


def add_text(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    text: str,
    **kwargs,
):
    shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    set_text(shape, text, **kwargs)
    return shape


def add_box(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    *,
    fill: str = WHITE,
    line: str | None = LINE,
    radius: bool = True,
):
    kind = (
        MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE
        if radius
        else MSO_AUTO_SHAPE_TYPE.RECTANGLE
    )
    shape = slide.shapes.add_shape(
        kind, Inches(x), Inches(y), Inches(w), Inches(h)
    )
    set_fill(shape, fill)
    set_line(shape, line)
    return shape


def add_title(slide, title: str, size: float = 28) -> None:
    stripe = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.RECTANGLE,
        Inches(0.51),
        Inches(0.21),
        Inches(0.08),
        Inches(0.57),
    )
    set_fill(stripe, TEAL)
    set_line(stripe, None)
    add_text(
        slide,
        0.72,
        0.17,
        12.15,
        0.65,
        title,
        size=size,
        color=TEAL,
        bold=True,
        font=FONT_TITLE,
        valign=MSO_ANCHOR.MIDDLE,
    )


def add_label(
    slide,
    x: float,
    y: float,
    w: float,
    text: str,
    *,
    fill: str = TEAL_3,
    color: str = WHITE,
    size: float = 13,
):
    box = add_box(slide, x, y, w, 0.36, fill=fill, line=None, radius=True)
    set_text(
        box,
        text,
        size=size,
        color=color,
        bold=True,
        align=PP_ALIGN.CENTER,
        valign=MSO_ANCHOR.MIDDLE,
        margin=0.02,
    )
    return box


def add_page_numbers(prs: Presentation) -> None:
    for number, slide in enumerate(prs.slides, 1):
        for shape in list(slide.shapes):
            if (
                shape.shape_type in (MSO_SHAPE_TYPE.TEXT_BOX, MSO_SHAPE_TYPE.PLACEHOLDER)
                and hasattr(shape, "text")
                and shape.text.strip().isdigit()
                and shape.top >= Inches(6.8)
            ):
                remove_shape(shape)
        add_text(
            slide,
            12.55,
            7.15,
            0.35,
            0.2,
            str(number),
            size=9,
            color="8A979E",
            align=PP_ALIGN.RIGHT,
            valign=MSO_ANCHOR.MIDDLE,
            margin=0,
        )


def set_notes(slide, text: str) -> None:
    try:
        slide.notes_slide.notes_text_frame.text = text
    except Exception:
        pass


def format_paragraph(
    p,
    text: str,
    *,
    size: float,
    color: str = INK,
    bold: bool = False,
    font: str = FONT_BODY,
    before: float = 0,
    after: float = 4,
    bullet: bool = False,
    level: int = 0,
) -> None:
    p.text = ""
    p.level = level
    p.space_before = Pt(before)
    p.space_after = Pt(after)
    p.line_spacing = 1.0
    if bullet:
        p.text = "• "
    r = p.add_run()
    r.text = text
    r.font.name = font
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.color.rgb = rgb(color)


def write_specs(shape, specs: list[dict], *, margin: float = 0.1) -> None:
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(margin)
    tf.margin_right = Inches(margin)
    tf.margin_top = Inches(margin)
    tf.margin_bottom = Inches(margin)
    for index, spec in enumerate(specs):
        p = tf.paragraphs[0] if index == 0 else tf.add_paragraph()
        format_paragraph(p, **spec)


def update_slide_2(slide) -> None:
    panel = add_box(
        slide, 0.75, 5.72, 11.85, 0.92, fill=TEAL_MIST, line="B9D7D9"
    )
    write_specs(
        panel,
        [
            {
                "text": "法規提示｜《預算綱要法施行細則》第七十六條",
                "size": 11,
                "color": MUTED,
                "bold": True,
                "after": 2,
            },
            {
                "text": "預算轉移僅具補充性——如結餘出現盈餘，則相應縮減預算轉移",
                "size": 17,
                "color": TEAL_2,
                "bold": True,
                "after": 0,
            },
        ],
        margin=0.12,
    )


def update_slide_3(slide) -> None:
    for shape in slide.shapes:
        if hasattr(shape, "text") and "估多了，科研額度要削減" in shape.text:
            shape.left = Inches(0.55)
            shape.top = Inches(6.98)
            shape.width = Inches(12.15)
            shape.height = Inches(0.33)
            set_text(
                shape,
                "估少了（實際低於預估），科研額度要削減；估多了（實際高於預估），多出的科研結餘也沒有額度供科研項目使用",
                size=15,
                color=TEAL_2,
                bold=True,
                font=FONT_TITLE,
                align=PP_ALIGN.CENTER,
                valign=MSO_ANCHOR.MIDDLE,
                margin=0,
            )
            break


def update_slide_5(slide) -> None:
    tables = [shape.table for shape in slide.shapes if shape.has_table]
    if not tables:
        raise RuntimeError("Slide 5 comparison table not found")
    table = tables[0]
    left = table.cell(0, 0)
    ltf = left.text_frame
    ltf.clear()
    ltf.word_wrap = True
    ltf.margin_left = Inches(0.16)
    ltf.margin_right = Inches(0.14)
    ltf.margin_top = Inches(0.12)
    ltf.margin_bottom = Inches(0.08)
    left_specs = [
        ("結餘轉為「開支」", 18, True, TEAL_2, 5),
        ("《公共財政管理制度》將結餘視為「額外可用資金」", 14, True, INK, 6),
        ("• 部門可編製補充預算", 14, False, INK, 4),
        ("• 上年度結餘全數納入「備用撥款」", 14, False, INK, 6),
        (
            "實質效果：擴大部門當年的總開支能力，資金可滾動堆積。",
            14,
            True,
            INK,
            0,
        ),
    ]
    for idx, (text, size, bold, color, after) in enumerate(left_specs):
        p = ltf.paragraphs[0] if idx == 0 else ltf.add_paragraph()
        p.space_after = Pt(after)
        p.line_spacing = 0.95
        r = p.add_run()
        r.text = text
        r.font.name = FONT_BODY
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.color.rgb = rgb(color)

    right = table.cell(0, 1)
    tf = right.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(0.16)
    tf.margin_right = Inches(0.14)
    tf.margin_top = Inches(0.12)
    tf.margin_bottom = Inches(0.08)
    specs = [
        ("結餘轉為「財政來源」", 18, True, TEAL_2, 4),
        ("《預算綱要法》將結餘視為「財政來源」", 14, False, INK, 5),
        ("《預算綱要法施行細則》第七十六條：", 13, True, TEAL, 3),
        (
            "「預算轉移僅具補充性，如包括轉自上一年度的預算執行結餘在內的實際徵收的收入較預算的金額多，則減少翌月申請作預算轉移的金額，減少的金額相當於多收的金額。」",
            13,
            False,
            INK,
            5,
        ),
        (
            "實質效果：超額收入／結餘同額減少政府撥款，開支額度維持不變。",
            14,
            True,
            GREEN,
            0,
        ),
    ]
    for idx, (text, size, bold, color, after) in enumerate(specs):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.space_after = Pt(after)
        p.line_spacing = 0.95
        r = p.add_run()
        r.text = text
        r.font.name = FONT_BODY
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.color.rgb = rgb(color)


def style_table_cell(
    cell,
    text: str,
    *,
    fill: str,
    color: str = INK,
    size: float = 11,
    bold: bool = False,
    align: PP_ALIGN = PP_ALIGN.CENTER,
) -> None:
    cell.fill.solid()
    cell.fill.fore_color.rgb = rgb(fill)
    cell.margin_left = Inches(0.03)
    cell.margin_right = Inches(0.03)
    cell.margin_top = Inches(0.02)
    cell.margin_bottom = Inches(0.02)
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf = cell.text_frame
    tf.clear()
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    p.space_after = Pt(0)
    p.line_spacing = 0.9
    r = p.add_run()
    r.text = text
    r.font.name = FONT_BODY
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.color.rgb = rgb(color)


def set_table_borders(table, color: str = "AFC1C6", width: str = "12700") -> None:
    from pptx.oxml.xmlchemy import OxmlElement
    from pptx.oxml.ns import qn

    for row in table.rows:
        for cell in row.cells:
            tc_pr = cell._tc.get_or_add_tcPr()
            for edge in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
                old = tc_pr.find(qn(edge))
                if old is not None:
                    tc_pr.remove(old)
                ln = OxmlElement(edge)
                ln.set("w", width)
                solid = OxmlElement("a:solidFill")
                srgb = OxmlElement("a:srgbClr")
                srgb.set("val", color)
                solid.append(srgb)
                ln.append(solid)
                dash = OxmlElement("a:prstDash")
                dash.set("val", "solid")
                ln.append(dash)
                tc_pr.append(ln)


def build_slide_7(slide) -> None:
    clear_slide(slide)
    add_title(slide, "預算管理核心問題（2）科研跨年度執行，預算須逐年編製", 27)
    add_text(
        slide,
        0.62,
        0.83,
        12.05,
        0.67,
        "科研收入集中於前三年到帳，但支出跨越五個財政年度。第四、第五年的開支，必須由前期結餘銜接。",
        size=17,
        color=INK,
        font=FONT_TITLE,
        valign=MSO_ANCHOR.MIDDLE,
    )
    add_label(
        slide,
        0.62,
        1.57,
        4.2,
        "例：總資助 1,200 萬｜資助三年",
        fill=NAVY,
        size=14,
    )
    timeline = add_box(
        slide, 4.95, 1.57, 7.72, 0.36, fill="EEF1FA", line="B9C1DD", radius=True
    )
    set_text(
        timeline,
        "2025年8月 — 2029年7月｜跨 5 個財政年度",
        size=14,
        color=NAVY,
        bold=True,
        align=PP_ALIGN.CENTER,
        valign=MSO_ANCHOR.MIDDLE,
        margin=0.02,
    )

    data = [
        ["", "", "2025年\n8–12月", "2026年", "2027年", "2028年", "2029年\n1–7月"],
        ["A", "開支預算", "400萬", "400萬", "650萬", "50萬", "50萬"],
        ["B", "實際開支", "150萬", "350萬", "580萬", "50萬", "50萬"],
        ["C=A−B", "預算結餘", "250萬", "50萬", "70萬", "—", "—"],
        ["D", "實際收入", "480萬", "360萬", "360萬", "—", "—"],
        ["E", "結轉自上年度", "—", "330萬", "340萬", "120萬", "70萬"],
        ["F=D+E−B", "年末結餘", "330萬", "340萬", "120萬", "70萬", "20萬"],
    ]
    shape = slide.shapes.add_table(
        len(data), len(data[0]), Inches(0.62), Inches(2.08), Inches(12.05), Inches(3.28)
    )
    table = shape.table
    widths = [0.82, 1.48, 1.95, 1.95, 1.95, 1.95, 1.95]
    for col, width in zip(table.columns, widths):
        col.width = Inches(width)
    for r, row in enumerate(data):
        table.rows[r].height = Inches(0.48 if r == 0 else 0.465)
        for c, value in enumerate(row):
            if r == 0:
                fill, color, bold, size = NAVY, WHITE, True, 11
            elif r in (4, 6):
                fill, color, bold, size = GREEN_PALE, GREEN, True, 11
            elif r % 2 == 0:
                fill, color, bold, size = "F3F6F7", INK, c < 2, 11
            else:
                fill, color, bold, size = WHITE, INK, c < 2, 11
            if c == 0 and r > 0:
                color = TEAL_2
                bold = True
            style_table_cell(
                table.cell(r, c),
                value,
                fill=fill,
                color=color,
                size=size,
                bold=bold,
            )
    set_table_borders(table)

    cumulative = [
        ["累計", "2025", "2026", "2027", "2028", "2029"],
        ["累計收入", "480萬", "840萬", "1,200萬", "1,200萬", "1,200萬"],
        ["累計開支", "150萬", "500萬", "1,080萬", "1,130萬", "1,180萬"],
        ["累計結餘", "330萬", "340萬", "120萬", "70萬", "20萬"],
    ]
    cshape = slide.shapes.add_table(
        4, 6, Inches(1.42), Inches(5.62), Inches(10.45), Inches(1.25)
    )
    ctable = cshape.table
    ctable.columns[0].width = Inches(1.55)
    for index in range(1, len(ctable.columns)):
        ctable.columns[index].width = Inches(1.78)
    for r, row in enumerate(cumulative):
        ctable.rows[r].height = Inches(0.31)
        for c, value in enumerate(row):
            fill = TEAL_3 if r == 0 else (TEAL_MIST if r == 3 else WHITE)
            color = WHITE if r == 0 else (TEAL_2 if r == 3 else INK)
            style_table_cell(
                ctable.cell(r, c),
                value,
                fill=fill,
                color=color,
                size=10,
                bold=(r in (0, 3) or c == 0),
            )
    set_table_borders(ctable)
    add_text(
        slide,
        9.72,
        6.91,
        2.15,
        0.23,
        "後兩年完全依賴前期結轉",
        size=10,
        color=RED,
        bold=True,
        align=PP_ALIGN.RIGHT,
        margin=0,
    )


def build_slide_9(slide) -> None:
    clear_slide(slide)
    add_title(slide, "預算管理核心問題（2）建議方向", 28)
    add_label(slide, 0.72, 1.05, 1.38, "一句話結論", fill=TEAL_3, size=13)
    conclusion = add_box(
        slide, 0.72, 1.47, 11.9, 1.56, fill=TEAL_MIST, line="B9D7D9", radius=True
    )
    set_text(
        conclusion,
        "在年度預算制度不變的前提下，建立適合跨年度科研項目的\n「滾動預算＋科研結餘銜接」機制",
        size=25,
        color=TEAL_2,
        bold=True,
        font=FONT_TITLE,
        align=PP_ALIGN.CENTER,
        valign=MSO_ANCHOR.MIDDLE,
        margin=0.12,
        line_spacing=0.95,
    )
    add_label(slide, 0.72, 3.45, 1.38, "具體做法", fill=ORANGE, size=13)
    add_text(
        slide,
        0.78,
        3.91,
        11.75,
        0.55,
        "每年編製預算時，清楚標示科研開支的結轉需要及財源缺口，作為下一年度預算編製的申報依據。",
        size=18,
        color=INK,
        bold=True,
        font=FONT_TITLE,
        align=PP_ALIGN.CENTER,
        valign=MSO_ANCHOR.MIDDLE,
    )
    steps = [
        ("01", "核實結轉需要", "按項目、年度及合同用途核對"),
        ("02", "標示財源缺口", "把「有結餘但無額度」量化"),
        ("03", "納入年度申報", "形成下一年度預算編製依據"),
    ]
    colors = [(TEAL_3, TEAL_MIST), (ORANGE, ORANGE_PALE), (RED, RED_PALE)]
    x_positions = [0.72, 4.73, 8.74]
    for (num, heading, body), (accent, pale), x in zip(steps, colors, x_positions):
        card = add_box(slide, x, 4.78, 3.55, 1.55, fill=pale, line=accent, radius=True)
        badge = slide.shapes.add_shape(
            MSO_AUTO_SHAPE_TYPE.OVAL,
            Inches(x + 0.18),
            Inches(5.03),
            Inches(0.55),
            Inches(0.55),
        )
        set_fill(badge, accent)
        set_line(badge, None)
        set_text(
            badge,
            num,
            size=11,
            color=WHITE,
            bold=True,
            align=PP_ALIGN.CENTER,
            valign=MSO_ANCHOR.MIDDLE,
            margin=0,
        )
        add_text(
            slide,
            x + 0.86,
            4.92,
            2.48,
            0.38,
            heading,
            size=17,
            color=accent,
            bold=True,
            font=FONT_TITLE,
        )
        add_text(
            slide,
            x + 0.86,
            5.38,
            2.4,
            0.66,
            body,
            size=13,
            color=INK,
            font=FONT_TITLE,
        )


def build_slide_10(slide) -> None:
    clear_slide(slide)
    add_title(
        slide,
        "預算管理核心問題（3）科研資金併入整體 ≠ 專款專用義務消失",
        25,
    )
    add_label(slide, 0.68, 1.02, 2.62, "《預算綱要法》第八條", fill=TEAL_3, size=13)
    quote = add_box(
        slide, 0.68, 1.43, 11.98, 1.31, fill=TEAL_MIST, line="B9D7D9", radius=True
    )
    set_text(
        quote,
        "「任何收入不得指定用於特定開支，但法律或合同明確規定、\n或私人資助按資助方意願用於特定開支者除外。」",
        size=20,
        color=TEAL_2,
        bold=True,
        font=FONT_TITLE,
        align=PP_ALIGN.CENTER,
        valign=MSO_ANCHOR.MIDDLE,
        margin=0.12,
        line_spacing=0.95,
    )
    cards = [
        (
            "一般原則",
            "收入原則上不得\n指定特定用途",
            TEAL_3,
            TEAL_MIST,
        ),
        (
            "法定例外",
            "法律／合同明文\n或私人資助方意願",
            ORANGE,
            ORANGE_PALE,
        ),
        (
            "校外科研資助",
            "屬第八條第二款例外\n仍具指定用途性質",
            GREEN,
            GREEN_PALE,
        ),
    ]
    xs = [0.75, 4.78, 8.81]
    for idx, ((heading, body, accent, pale), x) in enumerate(zip(cards, xs)):
        card = add_box(slide, x, 3.14, 3.77, 1.75, fill=pale, line=accent, radius=True)
        add_label(slide, x + 0.25, 3.36, 1.45, heading, fill=accent, size=12)
        add_text(
            slide,
            x + 0.22,
            3.88,
            3.33,
            0.76,
            body,
            size=18,
            color=accent,
            bold=True,
            font=FONT_TITLE,
            align=PP_ALIGN.CENTER,
            valign=MSO_ANCHOR.MIDDLE,
        )
        if idx < 2:
            arrow = slide.shapes.add_shape(
                MSO_AUTO_SHAPE_TYPE.CHEVRON,
                Inches(x + 3.77),
                Inches(3.73),
                Inches(0.5),
                Inches(0.55),
            )
            set_fill(arrow, "B6C9CD")
            set_line(arrow, None)
    conclusion = add_box(
        slide, 0.75, 5.35, 11.83, 1.08, fill="F2F7F4", line="ACCFB4", radius=True
    )
    set_text(
        conclusion,
        "結論｜即使會計上併入大學整體結餘，\n合同／法律層面的專款專用義務也不會因此自動消滅。",
        size=21,
        color=GREEN,
        bold=True,
        font=FONT_TITLE,
        align=PP_ALIGN.CENTER,
        valign=MSO_ANCHOR.MIDDLE,
        margin=0.1,
        line_spacing=0.95,
    )
    set_notes(
        slide,
        "法規依據：《預算綱要法》第八條。簡報正文依已確認中文表述整理。",
    )


def build_slide_11(slide) -> None:
    clear_slide(slide)
    add_title(slide, "標示用途 ≠ 法律保護｜兩個層次不能混為一談", 27)
    add_text(
        slide,
        0.68,
        0.9,
        12.0,
        0.5,
        "同樣談「用途」，預算分類與法律除外的效果完全不同。",
        size=18,
        color=MUTED,
        font=FONT_TITLE,
        align=PP_ALIGN.CENTER,
        valign=MSO_ANCHOR.MIDDLE,
    )
    left = add_box(slide, 0.68, 1.55, 5.75, 4.48, fill=TEAL_MIST, line=TEAL_3, radius=True)
    right = add_box(slide, 6.9, 1.55, 5.75, 4.48, fill=ORANGE_PALE, line=ORANGE, radius=True)
    add_label(slide, 0.96, 1.83, 2.72, "分類列明｜第九、二十條", fill=TEAL_3, size=14)
    add_label(slide, 7.18, 1.83, 2.82, "法律保護｜第八條第二款", fill=ORANGE, size=14)
    write_specs(
        left,
        [
            {
                "text": "預算書上標示科研用途",
                "size": 21,
                "color": TEAL_2,
                "bold": True,
                "after": 12,
            },
            {
                "text": "屬於申報透明度與分類管理",
                "size": 16,
                "color": INK,
                "bold": False,
                "bullet": True,
                "after": 9,
            },
            {
                "text": "有助追蹤，但不改變第七十六條按總額計算的抵銷機制",
                "size": 16,
                "color": INK,
                "bold": False,
                "bullet": True,
                "after": 9,
            },
            {
                "text": "單靠「列明用途」不足以免於抵銷",
                "size": 16,
                "color": TEAL_2,
                "bold": True,
                "bullet": True,
                "after": 0,
            },
        ],
        margin=0.32,
    )
    write_specs(
        right,
        [
            {
                "text": "法律／合同明文的指定用途",
                "size": 21,
                "color": ORANGE,
                "bold": True,
                "after": 12,
            },
            {
                "text": "決定資金本身是否具有專款義務",
                "size": 16,
                "color": INK,
                "bold": False,
                "bullet": True,
                "after": 9,
            },
            {
                "text": "若要真正免於抵銷，仍須把除外效力寫入相關法律／合同",
                "size": 16,
                "color": INK,
                "bold": False,
                "bullet": True,
                "after": 9,
            },
            {
                "text": "這是法律效果，不是報表呈現方式",
                "size": 16,
                "color": ORANGE,
                "bold": True,
                "bullet": True,
                "after": 0,
            },
        ],
        margin=0.32,
    )
    neq = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.OVAL,
        Inches(6.18),
        Inches(3.23),
        Inches(0.95),
        Inches(0.95),
    )
    set_fill(neq, WHITE)
    set_line(neq, "93A7AD", 1.5)
    set_text(
        neq,
        "≠",
        size=28,
        color=RED,
        bold=True,
        align=PP_ALIGN.CENTER,
        valign=MSO_ANCHOR.MIDDLE,
        margin=0,
    )
    conclusion = add_box(
        slide, 1.38, 6.28, 10.58, 0.56, fill="F7F4F0", line="D9C5B0", radius=True
    )
    set_text(
        conclusion,
        "分類列明解決「看得見」；法律除外才可能解決「不被抵銷」。",
        size=18,
        color=INK,
        bold=True,
        font=FONT_TITLE,
        align=PP_ALIGN.CENTER,
        valign=MSO_ANCHOR.MIDDLE,
        margin=0.03,
    )


def build_slide_12(slide) -> None:
    clear_slide(slide)
    add_title(slide, "第一階段｜內部可先行處理（即刻可行，無需財局批准）", 26)
    add_text(
        slide,
        0.68,
        0.88,
        12.0,
        0.46,
        "先把可追蹤、可估算、可申報的基礎做好。",
        size=18,
        color=MUTED,
        bold=True,
        font=FONT_TITLE,
        align=PP_ALIGN.CENTER,
        valign=MSO_ANCHOR.MIDDLE,
    )
    actions = [
        (
            "01",
            "分類列明",
            "年度預算清楚標示科研開支的結轉需要，形成下一年度申報依據。",
            TEAL_3,
            TEAL_MIST,
        ),
        (
            "02",
            "內部標註／備查子帳",
            "會計上即使併入整體結餘，內部仍保留科研屬性與可追溯紀錄。",
            ORANGE,
            ORANGE_PALE,
        ),
        (
            "03",
            "及早分類三類結餘",
            "每年結算主動區分「下年度用／往後年度用／預計退回」。",
            GREEN,
            GREEN_PALE,
        ),
        (
            "04",
            "凍結前評估最低維持額度",
            "先核實項目最低運作所需，避免因全面凍結而令已核准項目停擺。",
            RED,
            RED_PALE,
        ),
    ]
    positions = [(0.68, 1.55), (6.83, 1.55), (0.68, 4.02), (6.83, 4.02)]
    for (num, heading, body, accent, pale), (x, y) in zip(actions, positions):
        card = add_box(slide, x, y, 5.82, 2.05, fill=pale, line=accent, radius=True)
        badge = slide.shapes.add_shape(
            MSO_AUTO_SHAPE_TYPE.OVAL,
            Inches(x + 0.25),
            Inches(y + 0.28),
            Inches(0.62),
            Inches(0.62),
        )
        set_fill(badge, accent)
        set_line(badge, None)
        set_text(
            badge,
            num,
            size=12,
            color=WHITE,
            bold=True,
            align=PP_ALIGN.CENTER,
            valign=MSO_ANCHOR.MIDDLE,
            margin=0,
        )
        add_text(
            slide,
            x + 1.02,
            y + 0.22,
            4.45,
            0.48,
            heading,
            size=20,
            color=accent,
            bold=True,
            font=FONT_TITLE,
        )
        add_text(
            slide,
            x + 1.02,
            y + 0.78,
            4.35,
            0.98,
            body,
            size=15,
            color=INK,
            font=FONT_TITLE,
        )
    add_label(
        slide,
        4.87,
        6.46,
        3.58,
        "內部治理先行｜資料基礎先行",
        fill=TEAL_2,
        size=13,
    )


def build_slide_13(slide) -> None:
    clear_slide(slide)
    add_title(slide, "第二階段｜向財局尋求協助的方向", 28)
    add_text(
        slide,
        0.68,
        0.88,
        12.0,
        0.46,
        "建立在內部分類、核實及追蹤機制已落實的基礎上。",
        size=17,
        color=MUTED,
        font=FONT_TITLE,
        align=PP_ALIGN.CENTER,
        valign=MSO_ANCHOR.MIDDLE,
    )
    left = add_box(slide, 0.68, 1.5, 5.82, 4.75, fill=TEAL_MIST, line=TEAL_3, radius=True)
    right = add_box(slide, 6.83, 1.5, 5.82, 4.75, fill=ORANGE_PALE, line=ORANGE, radius=True)
    add_label(slide, 0.98, 1.78, 1.25, "路徑一", fill=TEAL_3, size=14)
    add_label(slide, 7.13, 1.78, 1.25, "路徑二", fill=ORANGE, size=14)
    add_text(
        slide,
        0.98,
        2.27,
        5.2,
        0.58,
        "調整撥款抵銷方式",
        size=23,
        color=TEAL_2,
        bold=True,
        font=FONT_TITLE,
    )
    add_text(
        slide,
        7.13,
        2.27,
        5.2,
        0.58,
        "正式申報追加開支額度",
        size=23,
        color=ORANGE,
        bold=True,
        font=FONT_TITLE,
    )
    write_specs(
        left,
        [
            {
                "text": "現況｜第七十六條按超額收入／結餘同額抵銷撥款，未為科研指定用途結餘設例外。",
                "size": 15,
                "color": INK,
                "bold": False,
                "after": 11,
            },
            {
                "text": "訴求｜比照第八條第二款精神，增列「科研指定用途結餘不計入抵銷公式」的除外條款。",
                "size": 15,
                "color": INK,
                "bold": False,
                "after": 11,
            },
            {
                "text": "性質｜制度／修法層級，屬較長期溝通方向。",
                "size": 15,
                "color": TEAL_2,
                "bold": True,
                "after": 0,
            },
        ],
        margin=0.34,
    )
    write_specs(
        right,
        [
            {
                "text": "不主張｜年度中途讓「補充性撥款」倒流科研；第四十九條例外範圍嚴格。",
                "size": 15,
                "color": INK,
                "bold": False,
                "after": 11,
            },
            {
                "text": "做法｜每年編製下一年度預算時，依已核實的結轉需要，正式申報相應開支額度。",
                "size": 15,
                "color": INK,
                "bold": False,
                "after": 11,
            },
            {
                "text": "性質｜現行法律框架內即可啟動的操作路徑。",
                "size": 15,
                "color": ORANGE,
                "bold": True,
                "after": 0,
            },
        ],
        margin=0.34,
    )
    # Keep the lower parts of the cards visually anchored without adding more prose.
    add_label(slide, 1.0, 5.6, 2.42, "制度層級｜較長期", fill=TEAL_3, size=12)
    add_label(slide, 7.15, 5.6, 2.75, "操作層級｜可即刻申報", fill=ORANGE, size=12)
    sequence = add_box(
        slide, 1.05, 6.49, 11.23, 0.45, fill="F4F7F8", line="C9D5D8", radius=True
    )
    set_text(
        sequence,
        "先內部建立可追溯資料  →  再以核實數據向財局提出「抵銷方式／追加額度」訴求",
        size=15,
        color=INK,
        bold=True,
        font=FONT_TITLE,
        align=PP_ALIGN.CENTER,
        valign=MSO_ANCHOR.MIDDLE,
        margin=0.02,
    )
    set_notes(
        slide,
        "法規依據：《預算綱要法施行細則》第七十六條；《預算綱要法》第八條第二款、第四十九條。",
    )


def build(source: Path, output: Path) -> None:
    prs = Presentation(str(source))
    if len(prs.slides) != 9:
        raise RuntimeError(f"Expected 9 source slides, found {len(prs.slides)}")

    update_slide_2(prs.slides[1])
    update_slide_3(prs.slides[2])
    update_slide_5(prs.slides[4])
    build_slide_7(prs.slides[6])
    build_slide_9(prs.slides[8])

    for builder in (build_slide_10, build_slide_11, build_slide_12, build_slide_13):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        clear_slide(slide)
        builder(slide)

    add_page_numbers(prs)
    output.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(output))


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("source", type=Path, help="Path to the 9-slide v2 source deck")
    parser.add_argument("output", type=Path, help="Path for the finished 13-slide deck")
    args = parser.parse_args()
    build(args.source, args.output)


if __name__ == "__main__":
    main()
