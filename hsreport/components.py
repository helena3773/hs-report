"""HS Report 디자인 요소. 모든 색은 테마 색(accent1=남색)을 참조하므로 테마만 바꾸면 전체 색이 바뀝니다."""
from __future__ import annotations

import math
import re

from lxml import etree
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

FONT = "Pretendard"
ACCENT = MSO_THEME_COLOR.ACCENT_1      # 남색 002060
ACCENT_MID = MSO_THEME_COLOR.ACCENT_2  # 중간 남색 4A6EB0
ACCENT_TINT = MSO_THEME_COLOR.ACCENT_3 # 연한 남색 DCE3F0
TEXT = MSO_THEME_COLOR.TEXT_1
MUTED = MSO_THEME_COLOR.TEXT_2
WHITE = MSO_THEME_COLOR.BACKGROUND_1
PANEL = MSO_THEME_COLOR.BACKGROUND_2
GRAY = MSO_THEME_COLOR.ACCENT_4
RULE_GRAY = RGBColor(0xD9, 0xD9, 0xD9)

LEFT, WIDTH = 0.35, 7.62
BOTTOM_LIMIT = 11.05  # 레이아웃 하단 구분선(11.22") 위

_counter = [0]


def _name(prefix: str) -> str:
    _counter[0] += 1
    return f"{prefix}-{_counter[0]}"


def _set_font(run, size, bold=False, color=TEXT, underline=False):
    font = run.font
    font.size = Pt(size)
    font.bold = bold
    font.underline = underline
    font.color.theme_color = color
    rpr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea", "a:cs"):
        element = rpr.find(qn(tag))
        if element is None:
            element = etree.SubElement(rpr, qn(tag))
        element.set("typeface", FONT)


def rich_runs(paragraph, text: str, size, color=TEXT, bold=False, underline=True):
    """**강조** 구간은 원본 덱처럼 굵게+밑줄로 표시합니다."""
    for index, part in enumerate(re.split(r"\*\*(.+?)\*\*", text)):
        if not part:
            continue
        run = paragraph.add_run()
        run.text = part
        emphasized = index % 2 == 1
        _set_font(run, size, bold=bold or emphasized, color=color, underline=underline and emphasized and not bold)


def textbox(slide, x, y, w, h, lines, size=10.3, color=TEXT, bold=False, align=PP_ALIGN.LEFT,
            anchor=MSO_ANCHOR.TOP, spacing=1.3, prefix="text"):
    shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    shape.name = _name(prefix)
    frame = shape.text_frame
    frame.word_wrap = True
    frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
    frame.vertical_anchor = anchor
    if isinstance(lines, str):
        lines = [lines]
    for index, line in enumerate(lines):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        paragraph.alignment = align
        paragraph.line_spacing = spacing
        rich_runs(paragraph, line, size, color, bold)
    return shape


def rect(slide, x, y, w, h, color=PANEL, prefix="box"):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.name = _name(prefix)
    shape.fill.solid()
    shape.fill.fore_color.theme_color = color
    shape.line.fill.background()
    shape.shadow.inherit = False
    return shape


def rule(slide, x, y, w, weight=0.75, color=ACCENT, prefix="rule"):
    line = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x), Inches(y), Inches(x + w), Inches(y))
    line.name = _name(prefix)
    line.line.width = Pt(weight)
    if isinstance(color, RGBColor):
        line.line.color.rgb = color
    else:
        line.line.color.theme_color = color
    return line


def wrap_lines(text: str, width_in: float, size_pt: float) -> int:
    """한글 기준 글자 폭으로 줄 수를 보수적으로 추정합니다."""
    plain = re.sub(r"\*\*", "", text)
    units = sum(1.0 if ord(c) > 0x2E80 else 0.55 for c in plain)
    per_line = max(1.0, width_in / (size_pt * 0.98 / 72))
    return max(1, math.ceil(units / per_line))


# ── 고정 요소 ──────────────────────────────────────────────────────────

def header(slide, section: str, headline: str, sub: str):
    holders = {ph.placeholder_format.idx: ph for ph in slide.placeholders}
    for idx, text, size, color, bold in ((103, section, 19, TEXT, True), (104, headline, 15.5, ACCENT, True),
                                         (105, sub, 9.5, MUTED, False)):
        frame = holders[idx].text_frame
        paragraph = frame.paragraphs[0]
        paragraph.alignment = PP_ALIGN.CENTER if idx != 103 else PP_ALIGN.LEFT
        rich_runs(paragraph, text, size, color, bold)


def caption(slide, y, text, x=LEFT, w=WIDTH):
    textbox(slide, x, y, w, 0.26, text, size=10, color=ACCENT, anchor=MSO_ANCHOR.BOTTOM, prefix="caption")
    rule(slide, x, y + 0.30, w, prefix="caprule")
    return y + 0.38


def source(slide, y, text, x=LEFT, w=WIDTH):
    lines = wrap_lines(text, w, 7.5)
    textbox(slide, x, y, w, 0.15 * lines, text, size=7.5, color=MUTED, spacing=1.15, prefix="source")
    return y + 0.15 * lines + 0.08


def kpi_grid(slide, y, items, columns=3):
    gap, h = 0.1, 1.12
    w = (WIDTH - gap * (columns - 1)) / columns
    for index, item in enumerate(items):
        col, row = index % columns, index // columns
        x, top = LEFT + col * (w + gap), y + row * (h + 0.10)
        rect(slide, x, top, w, h, prefix="kpi")
        textbox(slide, x + 0.12, top + 0.10, w - 0.24, 0.24, item["label"], size=9, color=MUTED, bold=True,
                anchor=MSO_ANCHOR.MIDDLE, prefix="kpilab")
        textbox(slide, x + 0.12, top + 0.34, w - 0.24, 0.46, item["value"], size=22, color=ACCENT, bold=True,
                anchor=MSO_ANCHOR.MIDDLE, prefix="kpival")
        textbox(slide, x + 0.12, top + 0.80, w - 0.24, 0.24, item.get("note", ""), size=8.5, color=MUTED,
                anchor=MSO_ANCHOR.MIDDLE, prefix="kpinote")
    rows = math.ceil(len(items) / columns)
    return y + rows * (h + 0.10) + 0.05


def label_rows(slide, y, rows, label_w=1.35):
    """원본의 '발생 사실 | 본문' 2열 서술 형식."""
    body_x = LEFT + label_w + 0.15
    body_w = WIDTH - label_w - 0.15
    for row in rows:
        lines = wrap_lines(row["body"], body_w, 10.3)
        label_lines = row["label"].split("\n")
        label_h = sum(wrap_lines(part, label_w, 10.5) for part in label_lines) * 0.19
        h = max(lines * 0.188 + 0.04, label_h)
        textbox(slide, LEFT, y + 0.01, label_w, h, label_lines, size=10.5, bold=True, align=PP_ALIGN.CENTER,
                spacing=1.25, prefix="label")
        textbox(slide, body_x, y, body_w, h, row["body"], size=10.3, spacing=1.3, align=PP_ALIGN.JUSTIFY,
                prefix="body")
        y += h + 0.16
    return y


def table(slide, y, header_cells, rows, ratios, x=LEFT, w=WIDTH, size=9.2, aligns=None, bold_first=True):
    widths = [w * ratio / sum(ratios) for ratio in ratios]
    heights = [0.32]
    for row in rows:
        lines = max(wrap_lines(str(cell), w - 0.14, size) for cell, w in zip(row, widths))
        heights.append(max(0.32, lines * 0.165 + 0.12))
    shape = slide.shapes.add_table(len(rows) + 1, len(widths), Inches(x), Inches(y),
                                   Inches(sum(widths)), Inches(sum(heights)))
    shape.name = _name("table")
    tbl = shape.table
    # 기본 표 스타일 줄무늬를 끄고 원본처럼 셀 단위로 서식을 줍니다.
    tbl_pr = shape._element.graphic.graphicData.tbl.tblPr
    for attribute in ("firstRow", "bandRow"):
        tbl_pr.set(attribute, "0")
    for index, w in enumerate(widths):
        tbl.columns[index].width = Inches(w)
    for r, h in enumerate(heights):
        tbl.rows[r].height = Inches(h)
    aligns = aligns or ["l"] * len(widths)
    for r, values in enumerate([header_cells, *rows]):
        for c, value in enumerate(values):
            cell = tbl.cell(r, c)
            cell.margin_left = cell.margin_right = Emu(54864)
            cell.margin_top = cell.margin_bottom = Emu(27432)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            frame = cell.text_frame
            frame.word_wrap = True
            paragraph = frame.paragraphs[0]
            paragraph.alignment = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}[aligns[c]]
            if r == 0:
                rich_runs(paragraph, str(value), size, WHITE, True)
                cell.fill.solid()
                cell.fill.fore_color.theme_color = ACCENT
            else:
                rich_runs(paragraph, str(value), size, TEXT, bold_first and c == 0, underline=False)
                cell.fill.solid()
                cell.fill.fore_color.theme_color = WHITE
            _cell_borders(cell, bottom=r > 0)
    return y + sum(heights) + 0.08


def _cell_borders(cell, bottom: bool):
    tc_pr = cell._tc.get_or_add_tcPr()
    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        line = etree.SubElement(tc_pr, qn(tag), w="9525" if (tag == "a:lnB" and bottom) else "0")
        if tag == "a:lnB" and bottom:
            fill = etree.SubElement(line, qn("a:solidFill"))
            etree.SubElement(fill, qn("a:srgbClr"), val="D9D9D9")
        else:
            etree.SubElement(line, qn("a:noFill"))
    # 테두리 요소는 tcPr 안에서 채우기보다 앞에 와야 합니다.
    fill = tc_pr.find(qn("a:solidFill"))
    if fill is not None:
        tc_pr.remove(fill)
        tc_pr.append(fill)


def bar_chart(slide, x, y, w, h, categories, values, number_format='+0.00;-0.00;0.00', horizontal=False):
    data = CategoryChartData(number_format=number_format)
    data.categories = categories
    data.add_series("변화", values)
    kind = XL_CHART_TYPE.BAR_CLUSTERED if horizontal else XL_CHART_TYPE.COLUMN_CLUSTERED
    frame = slide.shapes.add_chart(kind, Inches(x), Inches(y), Inches(w), Inches(h), data)
    frame.name = _name("chart")
    chart = frame.chart
    chart.has_legend = False
    chart.has_title = False
    chart.font.size = Pt(8)
    chart.font.name = FONT
    chart.font.color.theme_color = MUTED
    plot = chart.plots[0]
    plot.gap_width = 70
    plot.has_data_labels = True
    labels = plot.data_labels
    labels.number_format = number_format
    labels.number_format_is_linked = False
    labels.position = XL_LABEL_POSITION.OUTSIDE_END
    labels.font.size = Pt(8)
    labels.font.color.theme_color = TEXT
    series = plot.series[0]
    series.invert_if_negative = False
    for index, value in enumerate(values):
        point = series.points[index]
        point.format.fill.solid()
        point.format.fill.fore_color.theme_color = ACCENT if value >= 0 else GRAY
    value_axis, category_axis = chart.value_axis, chart.category_axis
    low, high = min(values + [0]), max(values + [0])
    span = (high - low) or 1
    unit = 0.5 if span <= 3 else 1.0 if span <= 8 else float(math.ceil(span / 6))
    value_axis.major_unit = unit
    value_axis.minimum_scale = math.floor((low - span * 0.3) / unit) * unit if low < 0 else 0
    value_axis.maximum_scale = math.ceil((high + span * 0.18) / unit) * unit if high > 0 else 0
    if horizontal:
        category_axis.reverse_order = True
    value_axis.has_major_gridlines = True
    value_axis.major_gridlines.format.line.color.rgb = RGBColor(0xE6, 0xE6, 0xE6)
    value_axis.format.line.fill.background()
    value_axis.tick_labels.font.size = Pt(7.5)
    category_axis.format.line.color.rgb = RGBColor(0xBF, 0xBF, 0xBF)
    category_axis.tick_labels.font.size = Pt(8)
    from pptx.enum.chart import XL_TICK_LABEL_POSITION
    category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW
    return y + h


def clustered_chart(slide, x, y, w, h, categories, series: dict, number_format='#,##0'):
    data = CategoryChartData(number_format=number_format)
    data.categories = categories
    for name, values in series.items():
        data.add_series(name, values)
    frame = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(x), Inches(y), Inches(w), Inches(h), data)
    frame.name = _name("chart")
    chart = frame.chart
    chart.font.size = Pt(8)
    chart.font.name = FONT
    chart.font.color.theme_color = MUTED
    chart.has_legend = len(series) > 1
    if chart.has_legend:
        from pptx.enum.chart import XL_LEGEND_POSITION
        chart.legend.position = XL_LEGEND_POSITION.TOP
        chart.legend.include_in_layout = False
        chart.legend.font.size = Pt(8)
    plot = chart.plots[0]
    plot.gap_width = 60
    plot.overlap = -10
    plot.has_data_labels = True
    plot.data_labels.number_format = number_format
    plot.data_labels.number_format_is_linked = False
    plot.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
    plot.data_labels.font.size = Pt(7.5)
    for series_obj, color in zip(plot.series, (ACCENT, ACCENT_MID, GRAY)):
        series_obj.invert_if_negative = False
        series_obj.format.fill.solid()
        series_obj.format.fill.fore_color.theme_color = color
    from pptx.enum.chart import XL_TICK_LABEL_POSITION
    chart.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW
    chart.category_axis.format.line.color.rgb = RGBColor(0xBF, 0xBF, 0xBF)
    chart.value_axis.major_gridlines.format.line.color.rgb = RGBColor(0xE6, 0xE6, 0xE6)
    chart.value_axis.format.line.fill.background()
    chart.value_axis.tick_labels.font.size = Pt(7.5)
    return y + h


def nodes(slide, y, items, x=LEFT, w=WIDTH, body_h=0.72, arrows=False, size=9.4):
    """원본의 체크포인트/타임라인 블록: 굵은 선 + 제목 + 회색 본문 상자."""
    count = len(items)
    arrow_w = 0.30 if arrows else 0
    gap = 0.12 + arrow_w
    node_w = (w - gap * (count - 1)) / count
    for index, item in enumerate(items):
        left = x + index * (node_w + gap)
        rule(slide, left, y, node_w, weight=1.0, prefix="noderule")
        textbox(slide, left, y + 0.02, node_w, 0.30, item["head"], size=10, color=ACCENT, bold=True,
                align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, prefix="nodehead")
        rule(slide, left, y + 0.34, node_w, weight=0.75, prefix="noderule")
        rect(slide, left, y + 0.38, node_w, body_h, prefix="nodebody")
        textbox(slide, left + 0.06, y + 0.38, node_w - 0.12, body_h, item["text"].split("\n"), size=size,
                align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, spacing=1.2, prefix="nodetext")
        if arrows and index < count - 1:
            arrow = slide.shapes.add_shape(MSO_SHAPE.CHEVRON, Inches(left + node_w + 0.08), Inches(y + 0.38 + body_h / 2 - 0.15),
                                           Inches(0.16), Inches(0.30))
            arrow.name = _name("arrow")
            arrow.fill.solid()
            arrow.fill.fore_color.theme_color = ACCENT
            arrow.line.fill.background()
    return y + 0.38 + body_h + 0.12


def bottom_line(slide, y, title, body):
    lines = wrap_lines(body, WIDTH - 0.5, 10)
    h = 0.55 + lines * 0.2
    rect(slide, LEFT, y, WIDTH, h, color=ACCENT, prefix="bottomline")
    textbox(slide, LEFT + 0.25, y + 0.15, WIDTH - 0.5, 0.28, title, size=12, color=WHITE, bold=True, prefix="text")
    textbox(slide, LEFT + 0.25, y + 0.47, WIDTH - 0.5, h - 0.55, body, size=10, color=WHITE, spacing=1.35,
            align=PP_ALIGN.JUSTIFY, prefix="text")
    return y + h + 0.1
