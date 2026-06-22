# -*- coding: utf-8 -*-
"""Programmatic slide-plan helpers for editable PPT generation.

The module provides a small local DSL: describe a slide as typed blocks, let
the helper choose a readable grid, then compile the plan into native PowerPoint
objects. It is intentionally conservative and works with python-pptx while
leaving harder geometry to smart_layout / OOXML / COM helpers.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Iterable, Literal, Optional, Sequence

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

import smart_layout as sl


BlockKind = Literal["title", "subtitle", "card", "table", "note", "metric"]


@dataclass(frozen=True)
class Theme:
    font: str = "微软雅黑"
    ink: str = "212925"
    muted: str = "5F6B66"
    primary: str = "2E7D32"
    primary_dark: str = "1B5E20"
    surface: str = "F4F9F1"
    surface_alt: str = "ECF4EC"
    line: str = "D8DED9"
    warn: str = "E65100"
    white: str = "FFFFFF"


@dataclass
class Block:
    kind: BlockKind
    title: str = ""
    body: str = ""
    rows: list[list[str]] = field(default_factory=list)
    weight: int = 1
    accent: str = ""
    role: str = ""
    rounded: bool = False  # 仅小元件（标签/胶囊/徽章）建议开；信息卡底默认直角

    @property
    def text(self) -> str:
        if self.kind == "table":
            return "\n".join(" ".join(r) for r in self.rows)
        return "\n".join(x for x in (self.title, self.body) if x)


@dataclass
class SlidePlan:
    title: str
    blocks: list[Block]
    subtitle: str = ""
    footer: str = ""
    section: str = ""
    layout: Literal["cards", "table", "mixed"] = "cards"


def rgb(value: str) -> RGBColor:
    return RGBColor.from_string(value.lstrip("#").upper())


def _set_font(run, size: float, theme: Theme, color: str, bold: bool = False) -> None:
    run.font.name = theme.font
    run.font.size = Pt(max(float(size), 14.0))
    run.font.bold = bold
    run.font.color.rgb = rgb(color)
    rpr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea", "a:cs"):
        el = rpr.find(qn(tag))
        if el is None:
            el = rpr.makeelement(qn(tag), {})
            rpr.append(el)
        el.set("typeface", theme.font)


def _textbox(slide, x, y, w, h, text: str, size: float, theme: Theme, color: str,
             bold: bool = False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
    shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = shape.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = Pt(2)
    tf.margin_top = tf.margin_bottom = Pt(1)
    p = tf.paragraphs[0]
    p.alignment = align
    p.space_after = Pt(0)
    p.line_spacing = 1.08
    r = p.add_run()
    r.text = text
    _set_font(r, size, theme, color, bold)
    return shape


def _fit_size(text, w, h, base: float = 14.0, max_pt: float = 22.0) -> float:
    """按框尺寸给字号：短文本放大装满框，长文本回到 14pt 下限。空文本/零尺寸返回下限。"""
    text = str(text or "")
    if not text.strip() or w <= 0 or h <= 0:
        return base
    longest = max((len(ln) for ln in text.split("\n")), default=1)
    lines = max(1, len([ln for ln in text.split("\n") if ln]))
    by_width = (w * 72 * 0.72) / max(longest, 1)
    by_height = (h * 72 * 0.68) / (lines * 1.2)
    return max(base, min(max_pt, by_width, by_height))


def _card(slide, box: sl.Box, block: Block, theme: Theme):
    # 信息卡底默认直角；仅 block.rounded=True 时用圆角（留给按钮/标签/胶囊等小元件）
    kind = MSO_SHAPE.ROUNDED_RECTANGLE if getattr(block, "rounded", False) else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(
        kind,
        Inches(box.x),
        Inches(box.y),
        Inches(box.w),
        Inches(box.h),
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = rgb(theme.surface)
    shape.line.color.rgb = rgb(theme.line)   # 弱分隔线，不用强调色描边
    shape.line.width = Pt(1)
    shape.shadow.inherit = False              # 去掉 python-pptx 默认阴影
    if kind == MSO_SHAPE.ROUNDED_RECTANGLE:
        shape.adjustments[0] = 0.06
    tf = shape.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.auto_size = MSO_AUTO_SIZE.NONE  # 防 PowerPoint 自动缩字到 14pt 以下
    tf.margin_left = tf.margin_right = Pt(8)
    tf.margin_top = tf.margin_bottom = Pt(5)
    tf.clear()
    p = tf.paragraphs[0]
    p.space_after = Pt(2)
    r = p.add_run()
    r.text = block.title
    _set_font(r, _fit_size(block.title, box.w - 0.4, box.h * 0.4), theme,
              block.accent or theme.primary_dark, True)
    if block.body:
        p2 = tf.add_paragraph()
        p2.space_after = Pt(0)
        p2.line_spacing = 1.08
        r2 = p2.add_run()
        r2.text = block.body
        _set_font(r2, _fit_size(block.body, box.w - 0.4, box.h * 0.5, max_pt=16),
                  theme, theme.ink, False)
    return shape


def _table(slide, box: sl.Box, block: Block, theme: Theme):
    rows = block.rows or [[block.title, block.body]]
    cols = max(len(r) for r in rows)
    shape = slide.shapes.add_table(
        len(rows),
        cols,
        Inches(box.x),
        Inches(box.y),
        Inches(box.w),
        Inches(box.h),
    )
    tbl = shape.table
    for c in range(cols):
        tbl.columns[c].width = int(shape.width / cols)
    for r, row in enumerate(rows):
        tbl.rows[r].height = int(shape.height / len(rows))
        for c in range(cols):
            cell = tbl.cell(r, c)
            cell.margin_left = cell.margin_right = Pt(4)
            cell.margin_top = cell.margin_bottom = Pt(2)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            cell.fill.fore_color.rgb = rgb(theme.primary if r == 0 else (theme.surface if r % 2 else theme.white))
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER if r == 0 else PP_ALIGN.LEFT
            p.text = str(row[c]) if c < len(row) else ""
            p.space_after = Pt(0)
            for run in p.runs:
                _set_font(run, 14, theme, theme.white if r == 0 else theme.ink, r == 0 or c == 0)
    return shape


def card_grid_plan(blocks: Sequence[Block], region: sl.Box, gap: float = 0.18) -> list[sl.Box]:
    labels = [b.title or b.body or f"block {i + 1}" for i, b in enumerate(blocks)]
    boxes = sl.adaptive_grid_boxes(labels, region, gap=gap, min_cell_w=2.15, min_cell_h=0.92)
    return [sl.Box(box.name, box.x, box.y, box.w, box.h, blocks[i].text if i < len(blocks) else box.text, "card", 14) for i, box in enumerate(boxes)]


def draw_slide_plan(slide, plan: SlidePlan, theme: Theme = Theme(), canvas=(13.333, 7.5)):
    """Compile a SlidePlan into editable PPT objects."""
    width, height = canvas
    _textbox(slide, 0.55, 0.32, width - 1.1, 0.48, plan.section or "", 14, theme, theme.primary, True)
    _textbox(slide, 0.55, 0.78, width - 1.1, 0.58, plan.title, 24, theme, theme.ink, True)
    if plan.subtitle:
        _textbox(slide, 0.55, 1.32, width - 1.1, 0.35, plan.subtitle, 14, theme, theme.muted)

    top = 1.82 if plan.subtitle else 1.55
    region = sl.Box("body", 0.65, top, width - 1.3, height - top - 0.72, may_contain=True)
    tables = [b for b in plan.blocks if b.kind == "table"]
    non_tables = [b for b in plan.blocks if b.kind != "table"]

    if plan.layout == "table" and tables:
        box = sl.Box("table", region.x, region.y, region.w, min(region.h, 0.48 * max(2, len(tables[0].rows))), tables[0].text)
        _table(slide, box, tables[0], theme)
        if len(plan.blocks) > 1:
            rest = [b for b in plan.blocks if b is not tables[0]]
            grid = card_grid_plan(rest, sl.Box("rest", region.x, box.bottom + 0.22, region.w, max(0.8, region.bottom - box.bottom - 0.22), may_contain=True))
            for b, bx in zip(rest, grid):
                _card(slide, bx, b, theme)
    elif plan.layout == "mixed" and tables and non_tables:
        left = sl.Box("left", region.x, region.y, region.w * 0.58, region.h, may_contain=True)
        right = sl.Box("right", left.right + 0.28, region.y, region.w - left.w - 0.28, region.h, may_contain=True)
        _table(slide, left, tables[0], theme)
        for b, bx in zip(non_tables, card_grid_plan(non_tables, right)):
            _card(slide, bx, b, theme)
    else:
        for b, bx in zip(plan.blocks, card_grid_plan(plan.blocks, region)):
            if b.kind == "table":
                _table(slide, bx, b, theme)
            else:
                _card(slide, bx, b, theme)

    if plan.footer:
        _textbox(slide, 0.65, height - 0.48, width - 1.3, 0.25, plan.footer, 14, theme, theme.primary_dark)
    return slide


def validate_plan(plan: SlidePlan, canvas=(13.333, 7.5)) -> list[str]:
    """Return high-level content issues before drawing."""
    issues: list[str] = []
    if not plan.title.strip():
        issues.append("slide title is empty")
    if not plan.blocks:
        issues.append("slide has no body blocks")
    if any(b.kind == "table" and len(b.rows) > 8 for b in plan.blocks):
        issues.append("table has more than 8 rows; summarize or split")
    region = sl.Box("body", 0.65, 1.55, canvas[0] - 1.3, canvas[1] - 2.2, may_contain=True)
    try:
        boxes = card_grid_plan(plan.blocks, region)
        issues.extend(sl.text_capacity_report(boxes))
    except Exception as exc:
        issues.append(str(exc))
    return issues
