# -*- coding: utf-8 -*-
"""Local icon library discovery for PPT generation.

Self-contained first: SVGs under assets/icons/<library>/ (open-source icon sets
referenced as git submodules — Lucide, Bootstrap, Tabler, Heroicons, Simple Icons).
Then optionally system npm layouts via NODE_PATH or a local node_modules, if present.
The caller can pass the result to pptx_helpers.add_svg_com. Initialize submodules with
`git submodule update --init` (see SKILL.md).
"""
from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
import os
import re
from typing import Iterable, Optional


ROOT = Path(__file__).resolve().parent
DEFAULT_NODE_MODULES = [
    Path(os.environ.get("NODE_PATH", "")),
    Path.cwd() / "node_modules",
]


@dataclass(frozen=True)
class IconHit:
    library: str
    name: str
    path: str


COMMON_LIBS = [
    ("lucide", ["lucide-static/icons", "lucide/icons", "lucide-react/dist/cjs/icons"]),
    ("fontawesome-solid", ["@fortawesome/free-solid-svg-icons/svgs/solid", "@fortawesome/fontawesome-free/svgs/solid"]),
    ("fontawesome-regular", ["@fortawesome/free-regular-svg-icons/svgs/regular", "@fortawesome/fontawesome-free/svgs/regular"]),
    ("fontawesome-brands", ["@fortawesome/free-brands-svg-icons/svgs/brands", "@fortawesome/fontawesome-free/svgs/brands"]),
    ("tabler", ["@tabler/icons/icons", "@tabler/icons-svg/icons"]),
    ("heroicons-outline", ["heroicons/24/outline", "@heroicons/react/24/outline"]),
    ("heroicons-solid", ["heroicons/24/solid", "@heroicons/react/24/solid"]),
    ("bootstrap", ["bootstrap-icons/icons"]),
    ("remix", ["remixicon/icons"]),
    ("material-symbols", ["material-symbols/svg-400/outlined", "material-symbols/svg-400/rounded"]),
    ("simple-icons", ["simple-icons/icons"]),
]


def _candidate_roots(extra_roots: Optional[Iterable[str | Path]] = None) -> list[Path]:
    roots = [ROOT / "icons"]
    roots.extend(p for p in DEFAULT_NODE_MODULES if str(p))
    if extra_roots:
        roots.extend(Path(p) for p in extra_roots)
    seen = set()
    out = []
    for root in roots:
        try:
            p = root.resolve()
        except Exception:
            continue
        if p in seen or not p.exists():
            continue
        seen.add(p)
        out.append(p)
    return out


def _norm(s: str) -> str:
    return re.sub(r"[^a-z0-9]+", "-", s.lower()).strip("-")


def _score(query: str, name: str) -> int:
    q = _norm(query)
    n = _norm(name)
    if q == n:
        return 100
    if n.startswith(q):
        return 85
    if q in n:
        return 70
    q_parts = [p for p in q.split("-") if p]
    return sum(12 for p in q_parts if p in n)


def iter_icon_svgs(extra_roots: Optional[Iterable[str | Path]] = None) -> Iterable[IconHit]:
    for root in _candidate_roots(extra_roots):
        if root.name == "icons" and root.parent == ROOT:
            # 自带图标库：按一级子目录归类为 library（适配 git submodule 各异的上游 SVG 结构）；
            # 子目录内递归取全部 SVG；直接放在 icons/ 根的散 SVG 归为 "local"。
            for sub in root.iterdir():
                if sub.is_dir():
                    for svg in sub.rglob("*.svg"):
                        yield IconHit(sub.name, svg.stem, str(svg))
                elif sub.suffix.lower() == ".svg":
                    yield IconHit("local", sub.stem, str(sub))
            continue
        for library, rels in COMMON_LIBS:
            for rel in rels:
                d = root / rel
                if not d.exists():
                    continue
                for svg in d.rglob("*.svg"):
                    yield IconHit(library, svg.stem, str(svg))


def search_local_icons(query: str, limit: int = 12, libraries: Optional[Iterable[str]] = None, extra_roots: Optional[Iterable[str | Path]] = None) -> list[IconHit]:
    allowed = {lib.lower() for lib in libraries} if libraries else None
    scored = []
    for hit in iter_icon_svgs(extra_roots):
        if allowed and hit.library.lower() not in allowed:
            continue
        score = _score(query, hit.name)
        if score > 0:
            scored.append((score, hit))
    scored.sort(key=lambda x: (-x[0], x[1].library, x[1].name))
    return [hit for _, hit in scored[:limit]]


def copy_icon(hit: IconHit | str, out_svg, color: Optional[str] = None) -> str:
    """Copy an SVG to out_svg and optionally replace currentColor/black fills."""
    src = Path(hit.path if isinstance(hit, IconHit) else hit)
    out = Path(out_svg)
    out.parent.mkdir(parents=True, exist_ok=True)
    text = src.read_text(encoding="utf-8", errors="ignore")
    if color:
        c = color.lstrip("#")
        text = text.replace("currentColor", f"#{c}")
        text = re.sub(r'(stroke|fill)="(?:#000|#000000|black)"', rf'\1="#{c}"', text, flags=re.I)
    out.write_text(text, encoding="utf-8")
    return str(out)


def library_summary(extra_roots: Optional[Iterable[str | Path]] = None) -> dict[str, int]:
    counts: dict[str, int] = {}
    for hit in iter_icon_svgs(extra_roots):
        counts[hit.library] = counts.get(hit.library, 0) + 1
    return dict(sorted(counts.items()))
