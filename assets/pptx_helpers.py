# -*- coding: utf-8 -*-
"""Reusable python-pptx primitives for in-place polishing of 汇报 PPT.
Conventions baked in: 微软雅黑 font, template palette, native bullets/labels,
in-place run replacement, native charts/tables, safe slide removal, image swap.

Import and use against the file the USER is iterating (never copy-from-original).
Render with PowerPoint COM SaveAs(pdf,32) then KILL POWERPNT (it leaves a lock).
"""
import copy
import re
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Emu, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR
from lxml import etree

A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
def qn(t): return '{%s}%s' % (A, t)
def IN(x): return Emu(int(x * 914400))         # inches -> EMU

# template palette
RED="C00000"; BLUE="0000FF"; ACC1="4472C4"; ORANGE="ED7D31"; GREEN="538135"
BLACK="262626"; GRAY="595959"; WHITE="FFFFFF"; FONT="微软雅黑"
MIN_FONT_PT = 14

# ---------- inspect (workflow steps 1-2) ----------
def _iter_shapes(shapes):
    for sh in shapes:
        yield sh
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _iter_shapes(sh.shapes)

def dump_structure(prs, notes_re=r'\{[^{}]{1,120}\}'):
    """Per-slide inventory: shape name/type, text, font sizes, inline {...} notes.
    工作流第 1 步：dump 结构 + 找内联批注 + 量字号谱，一次跑完。返回批注列表。"""
    pat = re.compile(notes_re); notes = []
    for i, s in enumerate(prs.slides, 1):
        print(f"--- slide {i} ---")
        for sh in _iter_shapes(s.shapes):
            kind = str(sh.shape_type).split(' ')[0] if sh.shape_type else '?'
            texts = []
            if sh.has_text_frame and sh.text_frame.text.strip():
                texts.append(sh.text_frame)
            if getattr(sh, 'has_table', False) and sh.has_table:
                texts += [c.text_frame for row in sh.table.rows for c in row.cells
                          if c.text_frame.text.strip()]
            if not texts:
                continue
            for tf in texts:
                szs = sorted({r.font.size.pt for p in tf.paragraphs for r in p.runs if r.font.size})
                txt = ' / '.join(t.strip() for t in tf.text.split('\n') if t.strip())
                print(f"  [{sh.shape_id}] {sh.name} ({kind}) sz={szs} | {txt[:80]}")
                notes += [(i, m) for m in pat.findall(tf.text)]
    if notes:
        print("=== 内联批注 ===")
        for i, m in notes: print(f"  slide {i}: {m}")
    return notes

def contact_sheet(pdf_path, out_png, cols=4, scale=0.5, zoom=1.6):
    """渲染出的 PDF -> 一张带页码的缩略图联系表 PNG（PyMuPDF，不锁源文件）。
    工作流第 2 步：先 COM SaveAs 出 PDF，再用这个看全貌、标问题页。"""
    import fitz
    src = fitz.open(pdf_path)
    n = len(src); rows = -(-n // cols)
    pw, ph = src[0].rect.width * scale, src[0].rect.height * scale
    pad, cap = 12, 14
    sheet = fitz.open()
    page = sheet.new_page(width=cols * (pw + pad) + pad, height=rows * (ph + pad + cap) + pad)
    for i in range(n):
        r, c = divmod(i, cols)
        x, y = pad + c * (pw + pad), pad + r * (ph + pad + cap)
        rect = fitz.Rect(x, y, x + pw, y + ph)
        page.show_pdf_page(rect, src, i)
        page.draw_rect(rect, color=(.6, .6, .6), width=.5)
        page.insert_text((x, y + ph + 11), f"P{i + 1:02d}", fontsize=8)
    page.get_pixmap(matrix=fitz.Matrix(zoom, zoom)).save(out_png)
    src.close(); sheet.close()
    return out_png

def _text_frames(sh):
    tfs = []
    if getattr(sh, 'has_text_frame', False) and sh.has_text_frame:
        tfs.append(sh.text_frame)
    if getattr(sh, 'has_table', False) and sh.has_table:
        tfs += [c.text_frame for row in sh.table.rows for c in row.cells]
    return tfs

def grep_text(prs, pattern):
    """正则搜全部文字（含组合和表格），返回 [(页码, 形状名, 命中的行)]。
    收尾搜模板残留示例文字用：grep_text(prs, '太赫兹|HR 外包')。"""
    pat = re.compile(pattern); hits = []
    for i, s in enumerate(prs.slides, 1):
        for sh in _iter_shapes(s.shapes):
            for tf in _text_frames(sh):
                for line in tf.text.split('\n'):
                    if pat.search(line):
                        hits.append((i, sh.name, line.strip()))
    for h in hits: print(f"  P{h[0]:02d} [{h[1]}] {h[2][:60]}")
    return hits

def small_text_report(prs, min_pt=14):
    """列出低于 min_pt 的文字（页码、形状、字号、文字开头），交付前必跑，对应 §9 字号下限。
    只统计显式设了字号的 run；继承母版字号的查不到，最终还是要看渲染图。"""
    rows = []
    for i, s in enumerate(prs.slides, 1):
        for sh in _iter_shapes(s.shapes):
            for tf in _text_frames(sh):
                for p in tf.paragraphs:
                    for r in p.runs:
                        if r.font.size and r.text.strip() and r.font.size.pt < min_pt:
                            rows.append((i, sh.name, round(r.font.size.pt, 1), r.text.strip()[:30]))
    for row in rows: print(f"  P{row[0]:02d} [{row[1]}] {row[2]}pt | {row[3]}")
    return rows

def enforce_min_font_size(prs, min_pt=MIN_FONT_PT):
    """把显式低于 min_pt 的文字抬到 min_pt，含普通形状、组合、表格和常见图表标签。
    保存前先跑它，再跑 small_text_report(prs, min_pt) 和渲染检查。"""
    changed = 0
    for s in prs.slides:
        for sh in _iter_shapes(s.shapes):
            for tf in _text_frames(sh):
                for p in tf.paragraphs:
                    for r in p.runs:
                        if r.font.size and r.font.size.pt < min_pt:
                            r.font.size = Pt(min_pt); changed += 1
            if getattr(sh, "has_chart", False) and sh.has_chart:
                ch = sh.chart
                if ch.has_title:
                    for p in ch.chart_title.text_frame.paragraphs:
                        for r in p.runs:
                            if r.font.size is None or r.font.size.pt < min_pt:
                                r.font.size = Pt(min_pt); changed += 1
                for plot in ch.plots:
                    if getattr(plot, "has_data_labels", False):
                        plot.data_labels.font.size = Pt(min_pt); changed += 1
                for axis_name in ("category_axis", "value_axis"):
                    try:
                        axis = getattr(ch, axis_name)
                        axis.tick_labels.font.size = Pt(min_pt); changed += 1
                    except Exception:
                        pass
    return changed

def vw(s):
    """文本的视觉宽度，单位 em：中文/全角 1.0，ASCII 0.5，空格 0.35，其余 0.8。"""
    w = 0.0
    for c in s:
        if '一' <= c <= '鿿' or '　' <= c <= '〿' or '＀' <= c <= '￯':
            w += 1.0
        elif c == ' ':
            w += 0.35
        elif c.isascii():
            w += 0.5
        else:
            w += 0.8
    return w

def est_capacity(shape, font_pt=None):
    """估算文本框容量：每行能放多少 em、最多几行、总容量。替换文字前拿 vw(新文字) 和
    capacity 比一比，明显超了就先精炼措辞（是重写概括，严禁砍半句加省略号硬塞）。
    font_pt 不传时取框内第一个显式字号，取不到按 14。是估算不是精确排版，结论仍以渲染图为准。"""
    if font_pt is None:
        szs = [r.font.size.pt for p in shape.text_frame.paragraphs for r in p.runs if r.font.size]
        font_pt = szs[0] if szs else 14.0
    w_pt = shape.width / 914400 * 72 - 14.4    # 默认左右内边距各 0.1 英寸
    h_pt = shape.height / 914400 * 72 - 7.2    # 默认上下内边距各 0.05 英寸
    cpl = max(1, int(w_pt / font_pt))
    lines = max(1, int(h_pt / (font_pt * 1.25)))
    return {'chars_per_line': cpl, 'max_lines': lines, 'capacity': cpl * lines, 'font_pt': font_pt}

def _bounds_in(shape):
    return (
        shape.left / 914400,
        shape.top / 914400,
        shape.width / 914400,
        shape.height / 914400,
    )

def _bbox_overlap(a, b, gap=0.0):
    ax, ay, aw, ah = a; bx, by, bw, bh = b
    return not (
        ax + aw + gap <= bx
        or bx + bw + gap <= ax
        or ay + ah + gap <= by
        or by + bh + gap <= ay
    )

def _bbox_contains(outer, inner, gap=0.0):
    ox, oy, ow, oh = outer; ix, iy, iw, ih = inner
    return (
        ox - gap <= ix
        and oy - gap <= iy
        and ox + ow + gap >= ix + iw
        and oy + oh + gap >= iy + ih
    )

def layout_overlap_report(slide, shapes=None, gap=0.03, text_only=True, ignore_containment=True):
    """Report likely accidental overlaps on a slide or a generated shape list.

    Use this after building a diagram. ``text_only=True`` checks text-bearing
    shapes, which avoids false positives for intentional backgrounds, bars and
    icon overlays. Set it to False when validating a strict layout plan.
    """
    src = list(shapes) if shapes is not None else list(_iter_shapes(slide.shapes))
    items = []
    for sh in src:
        if not hasattr(sh, "left") or not hasattr(sh, "top"):
            continue
        if text_only and not any(tf.text.strip() for tf in _text_frames(sh)):
            continue
        if getattr(sh, "width", 0) <= 0 or getattr(sh, "height", 0) <= 0:
            continue
        items.append((getattr(sh, "name", f"id-{getattr(sh, 'shape_id', '?')}"), _bounds_in(sh)))
    rows = []
    for i, (name_a, box_a) in enumerate(items):
        for name_b, box_b in items[i + 1:]:
            if not _bbox_overlap(box_a, box_b, gap):
                continue
            if ignore_containment and (_bbox_contains(box_a, box_b) or _bbox_contains(box_b, box_a)):
                continue
            rows.append((name_a, name_b))
    for a, b in rows:
        print(f"  overlap: {a} / {b}")
    return rows

# ---------- locate ----------
def byname(slide, name):
    for s in slide.shapes:
        if s.name == name: return s
    return None

def findtext(slide, sub):
    for s in slide.shapes:
        if s.has_text_frame and sub in s.text_frame.text: return s
    return None

# ---------- text building (preserves 微软雅黑, supports native bullets + bold lead) ----------
def L(t, sz=16, b=False, c=BLACK, bu=None, align='l', lead=None, lead_c=ACC1, italic=False):
    """One line spec. bu='•'/'✓' for a native bullet; lead= bold accent label before text."""
    return dict(t=t, sz=sz, b=b, c=c, bu=bu, align=align, lead=lead, lead_c=lead_c, italic=italic)

def _tmpl_rpr(tf):
    for p in tf._txBody.findall(qn('p')):
        r = p.find(qn('r'))
        if r is not None and r.find(qn('rPr')) is not None:
            return copy.deepcopy(r.find(qn('rPr')))
    return etree.Element(qn('rPr'))

def _setfont(rpr, ea=FONT):
    for tag in ('latin','ea','cs'):
        for e in rpr.findall(qn(tag)): rpr.remove(e)
    for tag in ('latin','ea','cs'):
        etree.SubElement(rpr, qn(tag)).set('typeface', ea)

def _add_run(p, tmpl, text, sz, bold, color, italic=False):
    r = etree.SubElement(p, qn('r')); rpr = copy.deepcopy(tmpl)
    for hl in rpr.findall(qn('highlight')): rpr.remove(hl)     # drop inherited highlight (yellow bug)
    rpr.set('sz', str(int(max(float(sz), MIN_FONT_PT)*100))); rpr.set('b', '1' if bold else '0')
    if italic: rpr.set('i', '1')
    for f in rpr.findall(qn('solidFill')): rpr.remove(f)
    if color:
        sf = etree.Element(qn('solidFill')); etree.SubElement(sf, qn('srgbClr')).set('val', color)
        rpr.insert(0, sf)
    _setfont(rpr); r.append(rpr)
    etree.SubElement(r, qn('t')).text = text

def set_lines(shape, lines):
    """Replace a text frame with native paragraphs/bullets. lines = list of L() dicts.
    NOTE: this REBUILDS the frame's runs. For a pure number swap prefer replace_in_runs()."""
    tf = shape.text_frame
    try: tf.word_wrap = True
    except Exception: pass
    body = tf._txBody; tmpl = _tmpl_rpr(tf)
    for p in body.findall(qn('p')): body.remove(p)
    for spec in lines:
        p = etree.SubElement(body, qn('p'))
        ppr = etree.SubElement(p, qn('pPr')); ppr.set('algn', spec.get('align') or 'l')
        if spec.get('bu'):
            ppr.set('marL', str(int(0.30*914400))); ppr.set('indent', str(-int(0.30*914400)))
            etree.SubElement(ppr, qn('buFont')).set('typeface','Arial')
            etree.SubElement(ppr, qn('buChar')).set('char', spec['bu'])
        else:
            ppr.set('marL','0'); ppr.set('indent','0'); etree.SubElement(ppr, qn('buNone'))
        sz = spec.get('sz',16); it = spec.get('italic',False)
        if spec.get('lead'):
            _add_run(p, tmpl, spec['lead'], sz, True, spec.get('lead_c',ACC1), it)
        _add_run(p, tmpl, spec['t'], sz, spec.get('b',False), spec.get('c',BLACK), it)
    return shape

def set_text_body_props(shape, margin_pt=4, anchor="mid", wrap=True, no_autofit=True):
    """OOXML-level text-box bodyPr control.

    Use when python-pptx cannot express the needed body properties. ``no_autofit``
    prevents PowerPoint from silently shrinking text below the deck minimum.
    """
    if not getattr(shape, "has_text_frame", False) or not shape.has_text_frame:
        return shape
    body = shape.text_frame._txBody
    body_pr = body.find(qn("bodyPr"))
    if body_pr is None:
        body_pr = etree.Element(qn("bodyPr"))
        body.insert(0, body_pr)
    margin = str(int(float(margin_pt) * 12700))
    body_pr.set("lIns", margin)
    body_pr.set("rIns", margin)
    body_pr.set("tIns", margin)
    body_pr.set("bIns", margin)
    body_pr.set("anchor", anchor)
    body_pr.set("wrap", "square" if wrap else "none")
    if no_autofit:
        for tag in ("noAutofit", "normAutofit", "spAutoFit"):
            for el in list(body_pr.findall(qn(tag))):
                body_pr.remove(el)
        etree.SubElement(body_pr, qn("noAutofit"))
    return shape

def settext_inplace(holder, newtext):
    """Replace text while keeping the FIRST run's formatting. holder = shape or table cell."""
    body = holder.text_frame._txBody; ps = body.findall(qn('p'))
    if not ps: return
    p0 = ps[0]; runs = p0.findall(qn('r'))
    if runs:
        t = runs[0].find(qn('t'))           # NB: lxml elements are falsy when childless — never use `or` here
        if t is None: t = etree.SubElement(runs[0], qn('t'))
        t.text = newtext
        for r in runs[1:]: p0.remove(r)
    for p in ps[1:]: body.remove(p)

def replace_in_runs(prs, mapping):
    """In-place substring replace across ALL runs (shapes + table cells). mapping={old:new}.
    The cleanest 'modify-replace' for number/term swaps — keeps every run's formatting."""
    n = 0
    for s in prs.slides:
        bodies = []
        for sh in s.shapes:
            if sh.has_text_frame: bodies.append(sh.text_frame._txBody)
            if sh.has_table:
                for row in sh.table.rows:
                    for c in row.cells: bodies.append(c.text_frame._txBody)
        for b in bodies:
            for r in b.findall('.//'+qn('r')):
                t = r.find(qn('t'))
                if t is not None and t.text:
                    nt = t.text
                    for o, v in mapping.items(): nt = nt.replace(o, v)
                    if nt != t.text: t.text = nt; n += 1
    return n

# ---------- shapes ----------
def remove_slide(prs, index):
    """PROPER slide removal: drop both the sldId and its relationship (avoids orphan part)."""
    R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    lst = prs.slides._sldIdLst; sid = list(lst)[index]
    rId = sid.get('{%s}id' % R); lst.remove(sid)
    if rId: prs.part.drop_rel(rId)

def delete_shape(shape):
    """Remove one shape from its slide tree."""
    shape._element.getparent().remove(shape._element)

def replace_table_with_rows(slide, table_shape, rows, header_fill=GREEN, zebra_fill="F3F9F1",
                            font_pt=MIN_FONT_PT, row_h_in=0.42):
    """Replace a dense table with a compact native table sized to actual rows.

    Use after summarizing a table. Do not blank unused old rows; rebuild the
    container so the slide does not keep a hollow table shell.
    """
    if not rows:
        delete_shape(table_shape)
        return None
    cols = max(len(r) for r in rows)
    l, t, w = table_shape.left, table_shape.top, table_shape.width
    old_h_in = table_shape.height / 914400
    new_h = IN(min(old_h_in, max(row_h_in * len(rows), 0.7)))
    delete_shape(table_shape)
    shape = slide.shapes.add_table(len(rows), cols, l, t, w, new_h)
    tbl = shape.table
    for c in range(cols):
        tbl.columns[c].width = int(w / cols)
    for r, row in enumerate(rows):
        tbl.rows[r].height = int(new_h / len(rows))
        for c in range(cols):
            cell = tbl.cell(r, c)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = cell.margin_right = Pt(3)
            cell.margin_top = cell.margin_bottom = Pt(2)
            cell.fill.solid()
            fill = header_fill if r == 0 else (zebra_fill if r % 2 else WHITE)
            cell.fill.fore_color.rgb = RGBColor.from_string(fill)
            p = cell.text_frame.paragraphs[0]
            p.text = str(row[c]) if c < len(row) else ""
            p.space_after = Pt(0)
            p.line_spacing = 1.08
            for run in p.runs:
                run.font.name = FONT
                run.font.size = Pt(max(float(font_pt), MIN_FONT_PT))
                run.font.bold = (r == 0 or c == 0)
                run.font.color.rgb = RGBColor.from_string(WHITE if r == 0 else BLACK)
    return shape

def swap_image(slide, picname, png_path):
    """Replace a picture's bytes in place (keeps position/size). picname or widest picture."""
    pic = byname(slide, picname)
    if pic is None:
        cs = [sh for sh in slide.shapes if sh.shape_type and 'PICTURE' in str(sh.shape_type)]
        pic = max(cs, key=lambda s: s.width) if cs else None
    part = pic.part.related_part(pic._element.blip_rId)
    with open(png_path, 'rb') as f: part._blob = f.read()
    return pic

def clone_move(slide, src, dx=0.0, dy=0.0):
    """Deep-copy a shape (fresh cNvPr id), shift by dx/dy inches. Good for symmetric cards."""
    el = copy.deepcopy(src._element)
    cnv = el.find('.//{%s}cNvPr' % P)
    if cnv is not None:
        ids = [int(c.get('id')) for c in slide.shapes._spTree.iter('{%s}cNvPr' % P) if c.get('id')]
        cnv.set('id', str((max(ids) if ids else 100) + 1))
    slide.shapes._spTree.append(el)
    new = next(sh for sh in slide.shapes if sh._element is el)
    new.left = src.left + IN(dx); new.top = src.top + IN(dy)
    return new

def recolor(shape, mapping):
    """Remap hardcoded srgbClr values in a shape's whole subtree (groups included).
    mapping={'1F4E79': '538135', ...}，key 大小写不敏感，'*' 表示其余全部映射到同一个色。
    用途：箭头/图标这类颜色写死（srgbClr）的素材贴进目标 deck 后重染成主题色。
    主题色（schemeClr）驱动的素材不用这个——整页 COM 粘贴时会自动跟目标主题走。
    返回改掉的节点数。"""
    norm = {k.upper().lstrip('#'): v.upper().lstrip('#') for k, v in mapping.items() if k != '*'}
    star = mapping.get('*')
    n = 0
    for el in shape._element.iter(qn('srgbClr')):
        old = (el.get('val') or '').upper()
        new = norm.get(old) or (star.upper().lstrip('#') if star else None)
        if new and new != old:
            el.set('val', new); n += 1
    return n

# ---------- native charts/tables (prefer over screenshots; CJK renders fine) ----------
def add_bar_chart(slide, l, t, w, h, cats, vals, title, color=GREEN, vmax=1.0):
    """Native horizontal bar chart. cats/vals top-to-bottom => pass ascending for best-on-top."""
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE
    cd = CategoryChartData(); cd.categories = cats; cd.add_series('s', tuple(vals))
    gf = slide.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, IN(l), IN(t), IN(w), IN(h), cd)
    ch = gf.chart; ch.has_legend = False
    ch.has_title = True; ch.chart_title.text_frame.text = title
    for r in ch.chart_title.text_frame.paragraphs[0].runs: r.font.size = Pt(MIN_FONT_PT); r.font.bold = True
    pl = ch.plots[0]; pl.has_data_labels = True
    pl.data_labels.number_format = '0.00'; pl.data_labels.number_format_is_linked = False
    pl.data_labels.font.size = Pt(MIN_FONT_PT)
    pl.series[0].format.fill.solid(); pl.series[0].format.fill.fore_color.rgb = RGBColor.from_string(color)
    ch.value_axis.minimum_scale = 0.0; ch.value_axis.maximum_scale = vmax
    return gf

def add_heatmap_table(slide, l, t, w, h, row_labels, col_labels, matrix, base=GREEN):
    """Native confusion-matrix-style table, cells shaded white->base by value (0..1)."""
    n = len(row_labels)
    tbl = slide.shapes.add_table(n+1, n+1, IN(l), IN(t), IN(w), IN(h)).table
    br, bg, bb = int(base[0:2],16), int(base[2:4],16), int(base[4:6],16)
    def cell(c, txt, fill=None, color="262626", bold=False, sz=MIN_FONT_PT):
        c.vertical_anchor = MSO_ANCHOR.MIDDLE
        for m in ('margin_left','margin_right','margin_top','margin_bottom'): setattr(c, m, Emu(0))
        if fill: c.fill.solid(); c.fill.fore_color.rgb = fill
        p = c.text_frame.paragraphs[0]; p.alignment = 2; p.text = txt
        for r in p.runs: r.font.size = Pt(max(float(sz), MIN_FONT_PT)); r.font.bold = bold; r.font.color.rgb = RGBColor.from_string(color)
    hdr = RGBColor(0x44,0x54,0x6A)
    cell(tbl.cell(0,0), '', hdr, "FFFFFF", True)
    for j,cl in enumerate(col_labels): cell(tbl.cell(0,j+1), cl, hdr, "FFFFFF", True)
    for i,rl in enumerate(row_labels):
        cell(tbl.cell(i+1,0), rl, hdr, "FFFFFF", True)
        for j in range(n):
            v = matrix[i][j]
            g = RGBColor(int(255-(255-br)*v), int(255-(255-bg)*v), int(255-(255-bb)*v))
            cell(tbl.cell(i+1,j+1), f"{v:.2f}", g, "FFFFFF" if v>0.5 else "262626")
    return tbl

# ---------- PowerPoint COM（渲染 / 跨文件克隆 / 插 SVG，全部自动收尾进程） ----------
import contextlib
import os
import subprocess

def _powerpnt_pids():
    out = subprocess.run(['tasklist', '/FI', 'IMAGENAME eq POWERPNT.EXE', '/FO', 'CSV'],
                         capture_output=True, text=True).stdout
    return {int(line.split('","')[1]) for line in out.splitlines() if line.startswith('"POWERPNT')}

@contextlib.contextmanager
def pp_app():
    """独立的 PowerPoint COM 进程。退出时 Quit 并只杀自己起的那个 PID，
    不碰用户开着的 PowerPoint，也不会留僵尸进程锁文件。"""
    import win32com.client
    before = _powerpnt_pids()
    app = win32com.client.DispatchEx('PowerPoint.Application')
    own = _powerpnt_pids() - before
    try:
        yield app
    finally:
        try: app.Quit()
        except Exception: pass
        for pid in own:
            subprocess.run(['taskkill', '/PID', str(pid), '/F'], capture_output=True)

def render_pdf(pptx, pdf=None):
    """整份 pptx 渲染成 PDF（带视频的页也按全尺寸出）。返回 pdf 路径，配合 contact_sheet 看全貌。"""
    pptx = os.path.abspath(pptx)
    pdf = os.path.abspath(pdf) if pdf else os.path.splitext(pptx)[0] + '.pdf'
    with pp_app() as app:
        p = app.Presentations.Open(pptx, True, False, False)
        p.SaveAs(pdf, 32); p.Close()
    return pdf

def verify_opens_com(pptx):
    """验证 pptx 能被 PowerPoint 读写打开——最严格的损坏检测。
    python-pptx 和 zipfile.testzip 能写出并通过、但 PowerPoint 打开时报
    0x80070570 (ERROR_FILE_CORRUPT，弹“是否修复”) 的文件，在读写模式下会被拒绝。
    每次保存后调用，返回 (ok, msg)；ok=False 时必须重生成该文件，不要留在交付目录。"""
    pptx = os.path.abspath(pptx)
    with pp_app() as app:
        try:
            p = app.Presentations.Open(pptx, False, False, False)  # 读写模式，最严格
            n = p.Slides.Count
            p.Close()
            return True, f'opens OK, {n} slides'
        except Exception as e:
            hr = getattr(e, 'hresult', None)
            tail = f' HR=0x{hr & 0xFFFFFFFF:08X}' if hr is not None else ''
            return False, f'{type(e).__name__}: {e}{tail}'

def verify_charts_com(pptx):
    """比对 PowerPoint 打开后识别的图表数与文件内 chart part 数。
    不一致说明有图表被 PowerPoint 静默“修复”删除（图表的嵌入 xlsx 是损坏高发区，
    常导致打开时弹“是否修复”后图表消失）。返回 (ok, msg)。含图表的 deck 交付前必查。"""
    import zipfile
    pptx = os.path.abspath(pptx)
    z = zipfile.ZipFile(pptx)
    file_charts = len([n for n in z.namelist()
                       if n.startswith('ppt/charts/chart') and n.endswith('.xml')])
    with pp_app() as app:
        try:
            p = app.Presentations.Open(pptx, True, False, False)  # 只读即可，只数图表
            seen = 0
            for sl in p.Slides:
                for sh in sl.Shapes:
                    try:
                        if int(sh.Type) == 3:  # msoChart
                            seen += 1
                    except Exception:
                        pass
            p.Close()
            return (seen == file_charts), f'文件chart_part={file_charts} PowerPoint识别图表={seen}'
        except Exception as e:
            return False, f'{type(e).__name__}: {e}'

def export_png(pptx, out_dir, nums=None, width=1280):
    """导出指定页（1 起的列表；None=全部）为 PNG，改完单页快速复查用。返回路径列表。
    注意：带视频的页这样导只会出缩略图，那种页改用 render_pdf 核对。"""
    pptx = os.path.abspath(pptx); out_dir = os.path.abspath(out_dir)
    os.makedirs(out_dir, exist_ok=True); out = []
    with pp_app() as app:
        p = app.Presentations.Open(pptx, True, False, False)
        h = round(width * p.PageSetup.SlideHeight / p.PageSetup.SlideWidth)
        for n in (nums or range(1, p.Slides.Count + 1)):
            f = os.path.join(out_dir, f'slide{n:02d}.png')
            p.Slides.Item(n).Export(f, 'PNG', width, h); out.append(f)
        p.Close()
    return out

def clone_slides_com(src, target, nums):
    """跨文件整页克隆：把 src 的第 nums 页（1 起的列表）按顺序贴到 target 末尾并保存。
    Paste 默认套 target 的主题，引用主题色的素材会自动换色（详见 LIBRARY-GUIDE 第〇节）。"""
    with pp_app() as app:
        t = app.Presentations.Open(os.path.abspath(src), True, False, False)
        d = app.Presentations.Open(os.path.abspath(target), False, False, False)
        for n in nums:
            t.Slides.Item(n).Copy(); d.Slides.Paste()
        d.Save(); t.Close(); d.Close()

def clone_shape_com(src, slide_num, shape, target, target_num, left_in=None, top_in=None):
    """跨文件拆组件：把 src 第 slide_num 页的某个形状（传名字或 1 起的序号，组合会整组过去）
    贴到 target 第 target_num 页并保存。left_in/top_in 单位英寸，不传保持原位置。"""
    with pp_app() as app:
        t = app.Presentations.Open(os.path.abspath(src), True, False, False)
        d = app.Presentations.Open(os.path.abspath(target), False, False, False)
        t.Slides.Item(slide_num).Shapes.Item(shape).Copy()
        pasted = d.Slides.Item(target_num).Shapes.Paste()
        if left_in is not None: pasted.Left = left_in * 72
        if top_in is not None: pasted.Top = top_in * 72
        d.Save(); t.Close(); d.Close()

def add_svg_com(target, slide_num, svg_path, left_in, top_in, w_in, h_in):
    """把 SVG 插成矢量 Graphic 对象并保存（python-pptx 不认 SVG，必须走 COM）。坐标尺寸英寸。"""
    with pp_app() as app:
        d = app.Presentations.Open(os.path.abspath(target), False, False, False)
        d.Slides.Item(slide_num).Shapes.AddPicture(os.path.abspath(svg_path), False, True,
                                                   left_in * 72, top_in * 72, w_in * 72, h_in * 72)
        d.Save(); d.Close()

# ---------- Iconify 在线图标（本地图标库不够时用，见 LIBRARY-GUIDE 第七节） ----------
def _http_get(url):
    # 裸 urllib 的默认 UA 会被 Iconify 拒（403），必须带个正常 UA
    import urllib.request
    req = urllib.request.Request(url, headers={'User-Agent': 'Mozilla/5.0'})
    with urllib.request.urlopen(req, timeout=15) as r:
        return r.read()

def search_icons(query, limit=8):
    """按英文单词搜图标（词组搜不到），返回 ['tabler:rocket', ...] 候选列表。"""
    import json, urllib.parse
    url = f'https://api.iconify.design/search?query={urllib.parse.quote(query)}&limit={limit}'
    return json.loads(_http_get(url))['icons']

def fetch_icon(name, out_svg, color='262626', height=64):
    """下载图标 SVG，颜色直接染成目标色（传 deck 主色就省掉重染）。name 形如 'tabler:rocket'。"""
    prefix, icon = name.split(':')
    url = f'https://api.iconify.design/{prefix}/{icon}.svg?color=%23{color.lstrip("#")}&height={height}'
    with open(out_svg, 'wb') as f:
        f.write(_http_get(url))
    return out_svg
