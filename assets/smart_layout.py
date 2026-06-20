# -*- coding: utf-8 -*-
"""Constraint-first layout helpers for editable PowerPoint diagrams.

This module does not draw slides by itself. It creates and validates a layout
plan before python-pptx turns the plan into native PPT shapes. The goal is to
avoid the common failure mode of hand-placed diagrams: text boxes overlap,
connectors run through labels, and long Chinese labels are forced into tiny
type.
"""
from __future__ import annotations

from dataclasses import dataclass, field
import math
from typing import Iterable, List, Optional, Sequence, Tuple

MIN_FONT_PT = 14


def visual_width(text: str) -> float:
    """Approximate text width in em. Chinese/full-width chars count as 1."""
    width = 0.0
    for ch in str(text or ""):
        if "\u4e00" <= ch <= "\u9fff" or "\u3000" <= ch <= "\u303f" or "\uff00" <= ch <= "\uffef":
            width += 1.0
        elif ch == " ":
            width += 0.35
        elif ch.isascii():
            width += 0.5
        else:
            width += 0.8
    return width


@dataclass(frozen=True)
class Box:
    """A planned shape box in inches."""

    name: str
    x: float
    y: float
    w: float
    h: float
    text: str = ""
    role: str = "shape"
    font_pt: float = MIN_FONT_PT
    may_contain: bool = False

    @property
    def left(self) -> float:
        return self.x

    @property
    def right(self) -> float:
        return self.x + self.w

    @property
    def top(self) -> float:
        return self.y

    @property
    def bottom(self) -> float:
        return self.y + self.h

    @property
    def cx(self) -> float:
        return self.x + self.w / 2

    @property
    def cy(self) -> float:
        return self.y + self.h / 2

    def inset(self, dx: float = 0.0, dy: float = 0.0, name: Optional[str] = None) -> "Box":
        return Box(name or self.name, self.x + dx, self.y + dy, self.w - 2 * dx, self.h - 2 * dy, self.text, self.role, self.font_pt, self.may_contain)


@dataclass(frozen=True)
class Connector:
    name: str
    source: str
    target: str
    start: Tuple[float, float]
    end: Tuple[float, float]


@dataclass
class LayoutPlan:
    """A diagram plan with boxes, connectors, and validation rules."""

    canvas: Box = field(default_factory=lambda: Box("slide", 0.0, 0.0, 13.333, 7.5, may_contain=True))
    min_gap: float = 0.08
    boxes: List[Box] = field(default_factory=list)
    connectors: List[Connector] = field(default_factory=list)

    def add_box(self, box: Box) -> Box:
        self.boxes.append(box)
        return box

    def add_connector(self, name: str, source: Box, target: Box) -> Connector:
        start, end = edge_points(source, target)
        conn = Connector(name, source.name, target.name, start, end)
        self.connectors.append(conn)
        return conn

    def validate(self) -> List[str]:
        issues: List[str] = []
        issues.extend(out_of_bounds_report(self.boxes, self.canvas))
        issues.extend(overlap_report(self.boxes, self.min_gap))
        issues.extend(text_capacity_report(self.boxes))
        issues.extend(connector_clearance_report(self.boxes, self.connectors, self.min_gap))
        return issues

    def require_valid(self) -> None:
        issues = self.validate()
        if issues:
            raise ValueError("layout validation failed:\n" + "\n".join(f"- {i}" for i in issues))


def overlaps(a: Box, b: Box, gap: float = 0.0) -> bool:
    return not (
        a.right + gap <= b.left
        or b.right + gap <= a.left
        or a.bottom + gap <= b.top
        or b.bottom + gap <= a.top
    )


def contains(outer: Box, inner: Box, gap: float = 0.0) -> bool:
    return (
        outer.left - gap <= inner.left
        and outer.right + gap >= inner.right
        and outer.top - gap <= inner.top
        and outer.bottom + gap >= inner.bottom
    )


def overlap_report(boxes: Sequence[Box], gap: float = 0.08) -> List[str]:
    issues: List[str] = []
    for i, a in enumerate(boxes):
        for b in boxes[i + 1 :]:
            if not overlaps(a, b, gap):
                continue
            if a.may_contain and contains(a, b):
                continue
            if b.may_contain and contains(b, a):
                continue
            issues.append(f"{a.name} overlaps {b.name}")
    return issues


def out_of_bounds_report(boxes: Sequence[Box], canvas: Box) -> List[str]:
    return [f"{b.name} is outside {canvas.name}" for b in boxes if not contains(canvas, b)]


def estimated_text_lines(text: str, box_w: float, font_pt: float = MIN_FONT_PT) -> int:
    usable_pt = max(1.0, box_w * 72 * 0.72)
    chars_per_line = max(1.0, usable_pt / max(float(font_pt), MIN_FONT_PT))
    return max(1, math.ceil(visual_width(text) / chars_per_line))


def text_capacity_ok(text: str, box_w: float, box_h: float, font_pt: float = MIN_FONT_PT) -> bool:
    lines = estimated_text_lines(text, box_w, font_pt)
    needed_pt = lines * max(float(font_pt), MIN_FONT_PT) * 1.25
    return needed_pt <= box_h * 72 * 0.78


def text_capacity_report(boxes: Sequence[Box]) -> List[str]:
    issues: List[str] = []
    for b in boxes:
        if not b.text:
            continue
        if b.font_pt < MIN_FONT_PT:
            issues.append(f"{b.name} uses {b.font_pt:.1f}pt")
        if not text_capacity_ok(b.text, b.w, b.h, b.font_pt):
            lines = estimated_text_lines(b.text, b.w, b.font_pt)
            issues.append(f"{b.name} text likely overflows: {lines} lines at {max(b.font_pt, MIN_FONT_PT):.0f}pt")
    return issues


def choose_grid(n: int, region: Box, min_cell_w: float = 1.7, min_cell_h: float = 0.78, gap: float = 0.14) -> Tuple[int, int, float, float]:
    """Pick a rows/cols grid that maximizes cell area while respecting minimums."""
    if n <= 0:
        return 0, 0, 0.0, 0.0
    best = None
    for cols in range(1, n + 1):
        rows = math.ceil(n / cols)
        cell_w = (region.w - gap * (cols - 1)) / cols
        cell_h = (region.h - gap * (rows - 1)) / rows
        if cell_w < min_cell_w or cell_h < min_cell_h:
            continue
        score = cell_w * cell_h - abs(cell_w / max(cell_h, 0.01) - 2.2) * 0.08
        if best is None or score > best[0]:
            best = (score, rows, cols, cell_w, cell_h)
    if best is None:
        raise ValueError(f"{n} items do not fit in {region.name}; split the diagram or enlarge the region")
    _, rows, cols, cell_w, cell_h = best
    return rows, cols, cell_w, cell_h


def grid_capacity(region: Box, min_cell_w: float = 1.7, min_cell_h: float = 0.78, gap: float = 0.14) -> int:
    cols = max(1, int((region.w + gap) // (min_cell_w + gap)))
    rows = max(1, int((region.h + gap) // (min_cell_h + gap)))
    return max(1, cols * rows)


def grid_boxes(names: Sequence[str], region: Box, gap: float = 0.14, min_cell_w: float = 1.7, min_cell_h: float = 0.78, role: str = "cell") -> List[Box]:
    rows, cols, cell_w, cell_h = choose_grid(len(names), region, min_cell_w, min_cell_h, gap)
    out: List[Box] = []
    for i, name in enumerate(names):
        r, c = divmod(i, cols)
        out.append(Box(str(name), region.x + c * (cell_w + gap), region.y + r * (cell_h + gap), cell_w, cell_h, str(name), role))
    return out


def adaptive_grid_boxes(
    names: Sequence[str],
    region: Box,
    gap: float = 0.14,
    min_cell_w: float = 1.7,
    min_cell_h: float = 0.78,
    role: str = "cell",
    font_pt: float = MIN_FONT_PT,
    overflow_label: str = "其余 {n} 项",
) -> List[Box]:
    """Return a non-overlapping grid, automatically grouping overflow if needed.

    The function never shrinks below 14pt and does not throw just because the
    caller passed too many items. If the region cannot hold every item, it keeps
    as many as fit and reserves the last cell for an editable overflow summary.
    """
    items = [str(n) for n in names if str(n)]
    if not items:
        return []

    def build(candidates: Sequence[str]) -> List[Box]:
        rows, cols, cell_w, cell_h = choose_grid(len(candidates), region, min_cell_w, min_cell_h, gap)
        boxes = []
        for i, name in enumerate(candidates):
            r, c = divmod(i, cols)
            boxes.append(Box(name, region.x + c * (cell_w + gap), region.y + r * (cell_h + gap), cell_w, cell_h, name, role, font_pt))
        return boxes

    for count in range(len(items), 0, -1):
        candidates = items[:count]
        if count < len(items):
            overflow_n = len(items) - count + 1
            candidates = items[: max(count - 1, 0)] + [overflow_label.format(n=overflow_n)]
        try:
            boxes = build(candidates)
        except ValueError:
            continue
        if not text_capacity_report(boxes):
            return boxes

    # Last resort: one large editable summary box. The caller still gets a
    # usable native shape instead of an exception or unreadable overlaps.
    summary = overflow_label.format(n=len(items))
    return [Box(summary, region.x, region.y, region.w, region.h, summary, role, font_pt)]


def stack_boxes(names: Sequence[str], region: Box, gap: float = 0.12, role: str = "stack") -> List[Box]:
    if not names:
        return []
    h = (region.h - gap * (len(names) - 1)) / len(names)
    if h < 0.65:
        raise ValueError(f"{len(names)} rows do not fit in {region.name}; split content or enlarge the region")
    return [Box(str(name), region.x, region.y + i * (h + gap), region.w, h, str(name), role) for i, name in enumerate(names)]


def adaptive_stack_boxes(
    names: Sequence[str],
    region: Box,
    gap: float = 0.12,
    min_row_h: float = 0.62,
    role: str = "stack",
    font_pt: float = MIN_FONT_PT,
    overflow_label: str = "其余 {n} 项",
) -> List[Box]:
    items = [str(n) for n in names if str(n)]
    if not items:
        return []
    capacity = max(1, int((region.h + gap) // (min_row_h + gap)))
    visible = min(len(items), capacity)
    if visible < len(items):
        items = items[: max(visible - 1, 0)] + [overflow_label.format(n=len(items) - visible + 1)]
    row_h = (region.h - gap * (len(items) - 1)) / len(items)
    return [Box(name, region.x, region.y + i * (row_h + gap), region.w, row_h, name, role, font_pt) for i, name in enumerate(items)]


def best_grid_count(n: int, region: Box, preferred_cols: Optional[int] = None, min_cell_w: float = 1.7, min_cell_h: float = 0.78, gap: float = 0.14) -> Tuple[int, int, float, float]:
    """Choose rows/cols for full content, favoring preferred columns when viable."""
    if preferred_cols:
        cols = max(1, min(preferred_cols, n))
        rows = math.ceil(n / cols)
        cell_w = (region.w - gap * (cols - 1)) / cols
        cell_h = (region.h - gap * (rows - 1)) / rows
        if cell_w >= min_cell_w and cell_h >= min_cell_h:
            return rows, cols, cell_w, cell_h
    return choose_grid(n, region, min_cell_w, min_cell_h, gap)


def edge_points(source: Box, target: Box) -> Tuple[Tuple[float, float], Tuple[float, float]]:
    """Return connector endpoints on shape edges, not at centers."""
    dx = target.cx - source.cx
    dy = target.cy - source.cy
    if abs(dx) * source.h > abs(dy) * source.w:
        sx = source.right if dx >= 0 else source.left
        sy = source.cy + dy / max(abs(dx), 0.001) * source.w / 2
    else:
        sx = source.cx + dx / max(abs(dy), 0.001) * source.h / 2
        sy = source.bottom if dy >= 0 else source.top
    if abs(dx) * target.h > abs(dy) * target.w:
        tx = target.left if dx >= 0 else target.right
        ty = target.cy - dy / max(abs(dx), 0.001) * target.w / 2
    else:
        tx = target.cx - dx / max(abs(dy), 0.001) * target.h / 2
        ty = target.top if dy >= 0 else target.bottom
    return (sx, sy), (tx, ty)


def _segment_intersects_box(p1: Tuple[float, float], p2: Tuple[float, float], box: Box, pad: float = 0.0) -> bool:
    x1, y1 = p1
    x2, y2 = p2
    left, right = box.left - pad, box.right + pad
    top, bottom = box.top - pad, box.bottom + pad
    if max(x1, x2) < left or min(x1, x2) > right or max(y1, y2) < top or min(y1, y2) > bottom:
        return False
    steps = max(8, int(math.hypot(x2 - x1, y2 - y1) / 0.05))
    for i in range(steps + 1):
        t = i / steps
        x = x1 + (x2 - x1) * t
        y = y1 + (y2 - y1) * t
        if left < x < right and top < y < bottom:
            return True
    return False


def connector_clearance_report(boxes: Sequence[Box], connectors: Sequence[Connector], gap: float = 0.08) -> List[str]:
    issues: List[str] = []
    lookup = {b.name: b for b in boxes}
    for c in connectors:
        for b in boxes:
            if b.name in (c.source, c.target):
                continue
            if _segment_intersects_box(c.start, c.end, b, gap):
                issues.append(f"{c.name} crosses {b.name}")
    missing = [c.name for c in connectors if c.source not in lookup or c.target not in lookup]
    issues.extend(f"{name} references missing endpoint" for name in missing)
    return issues


def plan_card_grid(region: Box, items: Sequence[dict], title_key: str = "title", body_key: str = "body", gap: float = 0.16) -> LayoutPlan:
    """Create a validated editable-card plan from data, splitting must happen upstream if it fails."""
    plan = LayoutPlan(canvas=region, min_gap=gap)
    labels = [str(item.get(title_key, f"item {i + 1}")) for i, item in enumerate(items)]
    for i, box in enumerate(grid_boxes(labels, region, gap=gap)):
        item = items[i]
        text = "\n".join(str(item.get(k, "")) for k in (title_key, body_key) if item.get(k))
        plan.add_box(Box(box.name, box.x, box.y, box.w, box.h, text=text, role="card", font_pt=MIN_FONT_PT))
    plan.require_valid()
    return plan
