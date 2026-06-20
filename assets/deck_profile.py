# -*- coding: utf-8 -*-
"""Extract and enforce a lightweight design profile for PPT decks.

The profile is intentionally simple: font families, common font-size bands,
dominant colors, slide size, and a safe content box. It gives generated
diagrams a source of truth instead of scattering literal colors and sizes.
"""
from __future__ import annotations

from collections import Counter
from dataclasses import asdict, dataclass
import json
from pathlib import Path
from typing import Iterable, Optional

from pptx.enum.shapes import MSO_SHAPE_TYPE


EMU_PER_IN = 914400
DEFAULT_FONT = "微软雅黑"
MIN_FONT_PT = 14


def _iter_shapes(shapes):
    for sh in shapes:
        yield sh
        if getattr(sh, "shape_type", None) == MSO_SHAPE_TYPE.GROUP:
            yield from _iter_shapes(sh.shapes)


def _text_frames(shape):
    out = []
    if getattr(shape, "has_text_frame", False) and shape.has_text_frame:
        out.append(shape.text_frame)
    if getattr(shape, "has_table", False) and shape.has_table:
        out.extend(cell.text_frame for row in shape.table.rows for cell in row.cells)
    return out


def _hex(rgb) -> Optional[str]:
    if rgb is None:
        return None
    try:
        return str(rgb).replace("#", "").upper()
    except Exception:
        return None


def _shape_colors(shape) -> Iterable[str]:
    try:
        if shape.fill and shape.fill.fore_color and shape.fill.fore_color.rgb:
            c = _hex(shape.fill.fore_color.rgb)
            if c:
                yield c
    except Exception:
        pass
    try:
        if shape.line and shape.line.color and shape.line.color.rgb:
            c = _hex(shape.line.color.rgb)
            if c:
                yield c
    except Exception:
        pass


def _font_name(run) -> Optional[str]:
    try:
        return run.font.name
    except Exception:
        return None


@dataclass
class DeckProfile:
    slide_width_in: float
    slide_height_in: float
    safe_box: tuple[float, float, float, float]
    fonts: list[str]
    font_sizes: list[float]
    colors: list[str]
    roles: dict[str, str]

    def color(self, role: str, default: str = "1D78FA") -> str:
        return self.roles.get(role, default)


def build_deck_profile(prs, max_colors: int = 8) -> DeckProfile:
    fonts: Counter[str] = Counter()
    sizes: Counter[float] = Counter()
    colors: Counter[str] = Counter()
    for slide in prs.slides:
        for shape in _iter_shapes(slide.shapes):
            for color in _shape_colors(shape):
                if color not in {"FFFFFF", "000000"}:
                    colors[color] += 1
            for tf in _text_frames(shape):
                for para in tf.paragraphs:
                    for run in para.runs:
                        if run.text.strip():
                            name = _font_name(run)
                            if name:
                                fonts[name] += 1
                            if run.font.size:
                                sizes[round(float(run.font.size.pt), 1)] += 1

    font_list = [name for name, _ in fonts.most_common(4)] or [DEFAULT_FONT]
    size_list = sorted({max(MIN_FONT_PT, size) for size, _ in sizes.most_common(8)})
    if not size_list:
        size_list = [14, 18, 24, 32]
    color_list = [color for color, _ in colors.most_common(max_colors)]
    primary = color_list[0] if color_list else "1D78FA"
    accent = color_list[1] if len(color_list) > 1 else primary
    roles = {
        "ink": "0F1423",
        "surface": "F7FBFF",
        "surface_alt": "F1F6FC",
        "stroke": "D7E4F1",
        "primary": primary,
        "accent": accent,
        "danger": "E05269",
    }
    width = prs.slide_width / EMU_PER_IN
    height = prs.slide_height / EMU_PER_IN
    margin_x = max(0.45, width * 0.045)
    margin_y = max(0.35, height * 0.065)
    return DeckProfile(
        slide_width_in=round(width, 3),
        slide_height_in=round(height, 3),
        safe_box=(round(margin_x, 3), round(margin_y, 3), round(width - margin_x * 2, 3), round(height - margin_y * 2, 3)),
        fonts=font_list,
        font_sizes=size_list,
        colors=color_list,
        roles=roles,
    )


def save_profile(profile: DeckProfile, path) -> str:
    path = Path(path)
    path.write_text(json.dumps(asdict(profile), ensure_ascii=False, indent=2), encoding="utf-8")
    return str(path)


def load_profile(path) -> DeckProfile:
    data = json.loads(Path(path).read_text(encoding="utf-8"))
    return DeckProfile(**data)


def assert_profile_lock(prs, profile: DeckProfile, allow_small_decorative: bool = False) -> list[str]:
    """Return profile violations; callers decide whether to fail or document exceptions."""
    issues: list[str] = []
    allowed_fonts = set(profile.fonts + [DEFAULT_FONT])
    allowed_colors = set(profile.colors + list(profile.roles.values()) + ["FFFFFF", "000000"])
    for slide_idx, slide in enumerate(prs.slides, 1):
        for shape in _iter_shapes(slide.shapes):
            for color in _shape_colors(shape):
                if allowed_colors and color not in allowed_colors:
                    issues.append(f"P{slide_idx} {getattr(shape, 'name', 'shape')} color #{color} outside profile")
            for tf in _text_frames(shape):
                for para in tf.paragraphs:
                    for run in para.runs:
                        if not run.text.strip():
                            continue
                        name = _font_name(run)
                        if name and name not in allowed_fonts:
                            issues.append(f"P{slide_idx} font {name} outside profile: {run.text[:20]}")
                        if run.font.size and run.font.size.pt < MIN_FONT_PT and not allow_small_decorative:
                            issues.append(f"P{slide_idx} {run.font.size.pt:.1f}pt below {MIN_FONT_PT}: {run.text[:20]}")
    return issues

