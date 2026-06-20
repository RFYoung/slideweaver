# -*- coding: utf-8 -*-
"""Render-level QA helpers for PPT previews.

These checks are heuristic by design. They do not replace visual inspection,
but they make contact-sheet review less subjective by flagging empty corners,
weak focus, low ink usage, and unbalanced compositions from exported PNGs.
"""
from __future__ import annotations

from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Iterable

from PIL import Image, ImageChops, ImageStat


@dataclass
class SlideQA:
    path: str
    focus: int
    balance: int
    density: int
    whitespace: int
    contrast: int

    @property
    def total(self) -> int:
        return round((self.focus + self.balance + self.density + self.whitespace + self.contrast) / 5)

    @property
    def flag(self) -> str:
        if min(self.focus, self.balance, self.density, self.whitespace, self.contrast) < 35 or self.total < 60:
            return "red"
        if min(self.focus, self.balance, self.density, self.whitespace, self.contrast) < 55 or self.total < 72:
            return "yellow"
        return "green"


def _content_mask(img: Image.Image, threshold: int = 18) -> Image.Image:
    bg = Image.new("RGB", img.size, "white")
    diff = ImageChops.difference(img.convert("RGB"), bg).convert("L")
    return diff.point(lambda p: 255 if p > threshold else 0)


def _quadrant_counts(mask: Image.Image) -> list[int]:
    w, h = mask.size
    boxes = [(0, 0, w // 2, h // 2), (w // 2, 0, w, h // 2), (0, h // 2, w // 2, h), (w // 2, h // 2, w, h)]
    return [ImageStat.Stat(mask.crop(box)).sum[0] / 255 for box in boxes]


def qa_png(path) -> SlideQA:
    path = Path(path)
    img = Image.open(path).convert("RGB")
    mask = _content_mask(img)
    w, h = img.size
    content_px = ImageStat.Stat(mask).sum[0] / 255
    area = w * h
    density_ratio = content_px / max(area, 1)

    qs = _quadrant_counts(mask)
    nonzero = [q for q in qs if q > 0]
    q_mean = sum(qs) / 4
    q_dev = sum(abs(q - q_mean) for q in qs) / max(sum(qs), 1)
    empty_bottom_right = qs[3] < max(q_mean * 0.28, area * 0.01)

    # Center of mass: a focused slide often has a clear mass near center or one
    # deliberate side. Extremely diffuse slides score lower.
    gray = mask
    xs = ys = total = 0
    pix = gray.load()
    step = max(1, min(w, h) // 240)
    for y in range(0, h, step):
        for x in range(0, w, step):
            v = pix[x, y]
            if v:
                xs += x
                ys += y
                total += 1
    if total:
        cx, cy = xs / total / w, ys / total / h
        center_dist = ((cx - 0.5) ** 2 + (cy - 0.5) ** 2) ** 0.5
    else:
        center_dist = 0.5

    stat = ImageStat.Stat(ImageChops.difference(img, Image.new("RGB", img.size, "white")).convert("L"))
    contrast_proxy = min(100, int(stat.rms[0] * 2.1))

    density = int(max(0, min(100, 100 - abs(density_ratio - 0.22) * 260)))
    whitespace = 45 if empty_bottom_right else int(max(55, min(100, 100 - q_dev * 85)))
    balance = int(max(0, min(100, 100 - q_dev * 110)))
    focus = int(max(0, min(100, 95 - center_dist * 95 - max(0, len(nonzero) - 3) * 4)))
    contrast = int(max(40, min(100, contrast_proxy)))
    return SlideQA(str(path), focus, balance, density, whitespace, contrast)


def qa_deck(png_paths: Iterable) -> list[SlideQA]:
    return [qa_png(path) for path in png_paths]


def write_report(rows: list[SlideQA], path) -> str:
    path = Path(path)
    lines = ["path,focus,balance,density,whitespace,contrast,total,flag"]
    for row in rows:
        d = asdict(row)
        lines.append(",".join(str(d[k]) for k in ("path", "focus", "balance", "density", "whitespace", "contrast")) + f",{row.total},{row.flag}")
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return str(path)
