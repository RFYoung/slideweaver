# -*- coding: utf-8 -*-
"""Image asset discovery and preview helpers for PPT work."""
from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
import csv
import json
import re
import shutil
from typing import Iterable, Optional
from urllib.parse import urlparse
from urllib.request import Request, urlopen

from PIL import Image, ImageOps, ImageDraw


ROOT = Path(__file__).resolve().parent
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff"}
DEFAULT_DIRS = [
    ROOT / "images",
    ROOT / "photos",
]


@dataclass(frozen=True)
class ImageHit:
    path: str
    width: int
    height: int
    aspect: float
    label: str


@dataclass(frozen=True)
class ImageSource:
    path_or_url: str
    source: str
    license: str
    author: str = ""
    page_url: str = ""
    notes: str = ""


def iter_images(extra_dirs: Optional[Iterable[str | Path]] = None, max_files: int = 2000) -> Iterable[ImageHit]:
    dirs = list(DEFAULT_DIRS)
    if extra_dirs:
        dirs.extend(Path(d) for d in extra_dirs)
    seen = set()
    count = 0
    for root in dirs:
        if not root.exists():
            continue
        for path in root.rglob("*"):
            if count >= max_files:
                return
            if path.suffix.lower() not in IMAGE_EXTS:
                continue
            try:
                rp = path.resolve()
            except Exception:
                continue
            if rp in seen:
                continue
            seen.add(rp)
            try:
                with Image.open(path) as img:
                    w, h = img.size
            except Exception:
                continue
            if w < 240 or h < 160:
                continue
            count += 1
            yield ImageHit(str(path), w, h, round(w / max(h, 1), 3), path.stem)


def search_images(query: str = "", extra_dirs: Optional[Iterable[str | Path]] = None, min_width: int = 600, limit: int = 24) -> list[ImageHit]:
    q = query.lower().strip()
    hits = []
    for hit in iter_images(extra_dirs):
        if hit.width < min_width:
            continue
        score = 0
        text = (hit.label + " " + hit.path).lower()
        if not q:
            score = hit.width * hit.height
        elif q in text:
            score = 10_000_000 + hit.width * hit.height
        else:
            parts = [p for p in q.replace("_", " ").replace("-", " ").split() if p]
            score = sum(1_000_000 for p in parts if p in text) + hit.width * hit.height // 1000
        if score > 0:
            hits.append((score, hit))
    hits.sort(key=lambda x: -x[0])
    return [h for _, h in hits[:limit]]


def write_inventory(hits: list[ImageHit], path) -> str:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(["path", "width", "height", "aspect", "label"])
        for h in hits:
            writer.writerow([h.path, h.width, h.height, h.aspect, h.label])
    return str(path)


def write_source_manifest(sources: list[ImageSource], path) -> str:
    """Record provenance for online/user-provided images used in a deck."""
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(
        json.dumps([s.__dict__ for s in sources], ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    return str(path)


def _safe_name(name: str, fallback: str = "image") -> str:
    stem = re.sub(r"[^A-Za-z0-9._-]+", "-", name).strip("-._")
    return stem or fallback


def cache_image_asset(src: str | Path, out_dir, name: Optional[str] = None) -> str:
    """Copy or download a selected image into a local asset cache."""
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    src_s = str(src)
    if src_s.lower().startswith(("http://", "https://")):
        parsed = urlparse(src_s)
        base = _safe_name(name or Path(parsed.path).name or "image")
        if "." not in Path(base).name:
            base = f"{base}.jpg"
        target = out / base
        req = Request(src_s, headers={"User-Agent": "Mozilla/5.0"})
        with urlopen(req, timeout=30) as resp:
            target.write_bytes(resp.read())
        return str(target)
    source = Path(src)
    base = _safe_name(name or source.name)
    target = out / base
    if source.resolve() != target.resolve():
        shutil.copy2(source, target)
    return str(target)


def contact_sheet(hits: list[ImageHit], out_png, thumb=(220, 140), cols=4) -> str:
    out_png = Path(out_png)
    out_png.parent.mkdir(parents=True, exist_ok=True)
    if not hits:
        Image.new("RGB", (thumb[0], thumb[1]), "white").save(out_png)
        return str(out_png)
    rows = (len(hits) + cols - 1) // cols
    pad = 18
    label_h = 28
    sheet = Image.new("RGB", (cols * (thumb[0] + pad) + pad, rows * (thumb[1] + label_h + pad) + pad), "white")
    draw = ImageDraw.Draw(sheet)
    for i, hit in enumerate(hits):
        r, c = divmod(i, cols)
        x = pad + c * (thumb[0] + pad)
        y = pad + r * (thumb[1] + label_h + pad)
        try:
            img = Image.open(hit.path).convert("RGB")
            img = ImageOps.contain(img, thumb)
            bg = Image.new("RGB", thumb, "F5F7FA")
            bg.paste(img, ((thumb[0] - img.width) // 2, (thumb[1] - img.height) // 2))
            sheet.paste(bg, (x, y))
            draw.text((x, y + thumb[1] + 4), f"{i+1}. {hit.label[:24]}", fill=(30, 36, 48))
        except Exception:
            draw.rectangle((x, y, x + thumb[0], y + thumb[1]), outline=(200, 200, 200))
            draw.text((x + 8, y + 8), f"{i+1}. unreadable", fill=(120, 0, 0))
    sheet.save(out_png)
    return str(out_png)
