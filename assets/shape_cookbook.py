# -*- coding: utf-8 -*-
"""高级形状速成：用 python-pptx 直接搭可编辑示意图，而不是堆几个方框。
每个函数画的是真正的几何形状（箭头、梯形、六边形、环形节点、泳道、分层架构），配主题色和居中文字，
返回画出来的形状列表，方便整体挪位或编组。

设计哲学：用这里的函数生成真正的几何形状（箭头、梯形、六边形、环形节点、泳道、分层架构），
比一排圆角矩形更稳定、更可复现。配色默认走主蓝，传 palette=GREEN 可整体换绿；文字黑白由
_contrast 按底色亮度自动选，保证可读。

用法示例：
    from pptx import Presentation
    import shape_cookbook as ck
    prs = Presentation(); prs.slide_width=ck.IN(13.333); prs.slide_height=ck.IN(7.5)
    s = prs.slides.add_slide(prs.slide_layouts[6])
    ck.chevron_process(s, ["立项","研发","中试","量产"])
    ck.pyramid(s, ["决策","运营","执行","感知","设备"], x=0.8, top=1.8, w=5.5, h=4.4)
    prs.save("demo.pptx")
"""
import math
from pptx.util import Emu, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
import smart_layout as sl

def IN(x): return Emu(int(x * 914400))
FONT  = "微软雅黑"
MIN_FONT_PT = 14
# 由浅到深的两套同系梯度（蓝跟模板主蓝；绿给新建偏好绿的场景）
BLUE  = ["DCE9FD", "9FC4FA", "5BA3F5", "1D78FA", "0F4FB5"]
GREEN = ["DDF1E6", "9FE3BE", "57C98A", "2E9E5B", "1C6B3D"]
CORAL = "E05269"   # 负值 / 强调
INK   = "0F1423"   # 深字
SURFACE = "F7FBFF"
SURFACE_ALT = "F1F6FC"
STROKE = "D7E4F1"
SHADOW = "E7EEF6"
HILITE = "FFFFFF"

def _ramp(palette, i, n):
    """在调色板里按位置取色，让一组形状由浅到深。带钳位，短 palette 也不越界。"""
    if not palette:
        raise ValueError("palette 不能为空")
    if n <= 1:
        return palette[len(palette) // 2]
    idx = round(i / (n - 1) * (len(palette) - 1))
    return palette[max(0, min(len(palette) - 1, idx))]

def _luminance(hexcolor):
    h = hexcolor.lstrip("#")
    r, g, b = (int(h[k:k + 2], 16) / 255.0 for k in (0, 2, 4))
    lin = lambda c: c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
    return 0.2126 * lin(r) + 0.7152 * lin(g) + 0.0722 * lin(b)

def _contrast(fill_hex, dark=INK, light="FFFFFF"):
    """按底色亮度自动选黑字或白字，保证可读。"""
    return light if _luminance(fill_hex) < 0.42 else dark

def _pt(sz):
    return max(float(sz), MIN_FONT_PT)

def _font(run, sz, color, bold, font=FONT):
    run.font.size = Pt(_pt(sz)); run.font.bold = bold
    run.font.color.rgb = RGBColor.from_string(color); run.font.name = font
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:ea", "a:cs"):
        e = rPr.find(qn(tag))
        if e is None:
            e = rPr.makeelement(qn(tag), {}); rPr.append(e)
        e.set("typeface", font)

def _label(shape, text, sz=None, color="FFFFFF", bold=True, anchor=MSO_ANCHOR.MIDDLE):
    tf = shape.text_frame; tf.word_wrap = True; tf.vertical_anchor = anchor
    for m in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
        setattr(tf, m, IN(0.05))
    if not text:
        return
    # 默认按形状尺寸自适应字号（短标签放大装满框 2/3 以上，14–22pt）；显式传 sz 则固定
    if sz is None:
        w_in = shape.width / 914400
        h_in = shape.height / 914400
        sz = _auto_label_size(text, w_in, h_in)
    for i, ln in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run(); r.text = ln; _font(r, sz, color, bold)

def _auto_label_size(text, w, h, base=MIN_FONT_PT, max_pt=22):
    """按形状尺寸给短标签放大字号；长文本回到 14pt。空文本/零尺寸返回下限。"""
    text = str(text or "")
    if not text.strip() or w <= 0 or h <= 0:
        return base
    lines = [ln for ln in text.split("\n") if ln]
    longest = max((len(ln) for ln in lines), default=1)
    line_count = max(1, len(lines))
    width_pt = w * 72 * 0.72
    height_pt = h * 72 * 0.68
    by_width = width_pt / max(longest, 1)
    by_height = height_pt / (line_count * 1.18)
    return max(base, min(max_pt, by_width, by_height))

def _textbox(slide, x, y, w, h, text, sz=MIN_FONT_PT, color=INK, bold=False, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE):
    tb = slide.shapes.add_textbox(IN(x), IN(y), IN(w), IN(h)); tf = tb.text_frame
    tf.word_wrap = True; tf.vertical_anchor = anchor
    p = tf.paragraphs[0]; p.alignment = align
    r = p.add_run(); r.text = text; _font(r, sz, color, bold)
    return tb

_NODE_KIND_ROUNDED = False  # 图形节点默认直角；需要圆角小元件改 True 或调 _node_kind(True)

def _node_kind(rounded: bool | None = None):
    """图形节点形状。默认直角 RECTANGLE（信息卡/节点底）；rounded=True 留给按钮/标签/胶囊等小元件。
    不传 rounded 时读模块开关 _NODE_KIND_ROUNDED（运行时改可生效，避免默认参数在定义时绑定的陷阱）。"""
    if rounded is None:
        rounded = _NODE_KIND_ROUNDED
    return MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE

def _arrow_adjust(shape, kind):
    """按形状尺寸调箭头形状的 adjustments，避免大框里箭头头部被稀释成细线。

    PowerPoint 箭头形状（CHEVRON / RIGHT_ARROW 等）的默认 adjustments 在大尺寸
    上会让头部占比过小，视觉上变成一根细棍。这里按宽度把头部占比拉回可见范围。"""
    w = shape.width / 914400.0
    try:
        if kind == MSO_SHAPE.CHEVRON:
            shape.adjustments[0] = max(0.38, min(0.55, 0.55 - (w - 1.5) * 0.02))
        elif kind in (MSO_SHAPE.RIGHT_ARROW, MSO_SHAPE.LEFT_ARROW,
                      MSO_SHAPE.UP_ARROW, MSO_SHAPE.DOWN_ARROW):
            shape.adjustments[0] = max(0.22, min(0.32, 2.6 / max(w, 1.0)))
            if len(shape.adjustments) > 1:
                shape.adjustments[1] = 0.72
    except Exception:
        pass

def _shape(slide, kind, x, y, w, h, fill, line=None, shadow=False):
    sp = slide.shapes.add_shape(kind, IN(x), IN(y), IN(w), IN(h))
    sp.fill.solid(); sp.fill.fore_color.rgb = RGBColor.from_string(fill)
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.color.rgb = RGBColor.from_string(line); sp.line.width = Pt(1)
    if not shadow:
        sp.shadow.inherit = False
    return sp

def _surface(slide, kind, x, y, w, h, fill=SURFACE, line=None, lift=True):
    """轻质感面板：可编辑形状 + 低对比托底，不使用截图或重阴影。"""
    out = []
    if lift and w >= 0.8 and h >= 0.45:
        out.append(_shape(slide, kind, x + 0.045, y + 0.055, w, h, SHADOW))
    main = _shape(slide, kind, x, y, w, h, fill, line=line)
    out.append(main)
    return main, out

def _hairline(slide, x, y, w, h=0.025, fill=HILITE):
    return _shape(slide, MSO_SHAPE.RECTANGLE, x, y, w, h, fill)

def _poly(slide, pts_inch, fill):
    """任意多边形（梯形/三角）。build_freeform 的本地坐标会取整，所以传 EMU 整数 + scale=1。"""
    e = [(round(x * 914400), round(y * 914400)) for x, y in pts_inch]
    fb = slide.shapes.build_freeform(e[0][0], e[0][1], scale=1.0)
    fb.add_line_segments(e[1:], close=True)
    sp = fb.convert_to_shape()
    sp.fill.solid(); sp.fill.fore_color.rgb = RGBColor.from_string(fill)
    sp.line.fill.background(); sp.shadow.inherit = False
    return sp

def _cap_items(items, max_items, summary_fmt="其余{n}项"):
    items = list(items or [])
    max_items = max(1, int(max_items))
    if len(items) <= max_items:
        return items
    hidden = len(items) - max_items + 1
    return items[: max_items - 1] + [summary_fmt.format(n=hidden)]

DIAGRAM_CATALOG = {
    "process": {
        "functions": ["chevron_process", "swimlane_process", "stage_roadmap", "gantt", "timeline"],
        "use_for": "步骤、阶段、计划、排期、前后依赖",
        "avoid_when": "节点没有先后关系，或每个节点需要大段解释",
    },
    "hierarchy": {
        "functions": ["pyramid", "funnel", "layered_architecture", "org_tree", "pillars"],
        "use_for": "分层、支撑、收敛、组织树、能力架构",
        "avoid_when": "层级关系不明确，只是并列清单",
    },
    "relationship": {
        "functions": ["radial", "cycle", "honeycomb", "fishbone"],
        "use_for": "中心扩散、闭环、模块网络、原因归因",
        "avoid_when": "节点多到需要阅读顺序或精确数值",
    },
    "comparison": {
        "functions": ["matrix2x2", "comparison", "waterfall", "kpi_cards"],
        "use_for": "现状目标、优劣、贡献拆解、指标摘要",
        "avoid_when": "没有明确对比轴或贡献方向",
    },
}

def diagram_catalog():
    """Return cookbook metadata for routing and prompt-time selection."""
    return DIAGRAM_CATALOG

def suggest_diagram(kind, count=None):
    """Pick a default diagram function name for a content structure."""
    entry = DIAGRAM_CATALOG.get(kind)
    if not entry:
        return None
    funcs = entry["functions"]
    if count is None:
        return funcs[0]
    if kind == "process" and count > 6:
        return "gantt"
    if kind == "relationship" and count > 6:
        return "honeycomb"
    if kind == "hierarchy" and count > 5:
        return "layered_architecture"
    return funcs[0]

# ---------------------------------------------------------------- 流程箭头
def chevron_process(slide, items, x=0.7, y=2.7, w=12.0, h=1.25, palette=BLUE, sz=None):
    """一排 V 形箭头串成的流程。items 是每段文字。字号默认按框自适应；传 sz 则固定。"""
    if not items:
        return []
    items = _cap_items(items, max(2, int(w // 1.20)))
    n = len(items); seg = w / (n - 0.18 * (n - 1))
    out = []
    for i, it in enumerate(items):
        sx = x + i * seg * 0.82
        fill = _ramp(palette, i, n)
        sp = _shape(slide, MSO_SHAPE.CHEVRON, sx, y, seg, h, fill)
        _arrow_adjust(sp, MSO_SHAPE.CHEVRON)
        _label(sp, it, sz=sz, color=_contrast(fill))
        out.append(sp)
    return out

# ---------------------------------------------------------------- 金字塔
def pyramid(slide, levels, x=4.2, top=1.7, w=5.5, h=4.3, palette=BLUE, gap=0.05, labels_right=False):
    """自上而下 N 层金字塔，顶层是三角。levels 从顶到底。默认把文字嵌进图形。"""
    if not levels:
        return []
    levels = _cap_items(levels, max(3, int(h // 0.58)))
    n = len(levels); cx = x + w / 2; lh = (h - gap * (n - 1)) / n
    out = []
    for i, lab in enumerate(levels):
        y0 = top + i * (lh + gap); tw = w * i / n; bw = w * (i + 1) / n
        fill = _ramp(palette, i, n)
        if i == 0:
            sp = _poly(slide, [(cx, y0), (cx + bw / 2, y0 + lh), (cx - bw / 2, y0 + lh)], fill)
        else:
            sp = _poly(slide, [(cx - tw / 2, y0), (cx + tw / 2, y0), (cx + bw / 2, y0 + lh), (cx - bw / 2, y0 + lh)], fill)
        out.append(sp)
        if labels_right:
            out.append(_textbox(slide, x + w + 0.2, y0, max(2.5, w * 0.7), lh, lab, sz=MIN_FONT_PT, align=PP_ALIGN.LEFT))
        else:
            _label(sp, lab, color=_contrast(fill))
    return out

# ---------------------------------------------------------------- 漏斗
def funnel(slide, levels, x=4.2, top=1.7, w=6.0, h=4.3, palette=BLUE, gap=0.05):
    """倒金字塔/漏斗，最宽在顶、逐级收窄。levels 从上到下。"""
    if not levels:
        return []
    levels = _cap_items(levels, max(3, int(h // 0.58)))
    n = len(levels); cx = x + w / 2; lh = (h - gap * (n - 1)) / n
    out = []
    for i, lab in enumerate(levels):
        y0 = top + i * (lh + gap)
        tw = w * (n - i) / n; bw = max(w * (n - i - 1) / n, w * 0.16)
        fill = _ramp(palette, i, n)
        sp = _poly(slide, [(cx - tw / 2, y0), (cx + tw / 2, y0), (cx + bw / 2, y0 + lh), (cx - bw / 2, y0 + lh)], fill)
        _label(sp, lab, color=_contrast(fill))
        out.append(sp)
    return out

# ---------------------------------------------------------------- 循环
def cycle(slide, items, cx=6.67, cy=4.0, r=2.2, node=1.25, center_text="", palette=BLUE, sz=None):
    """环形循环：中心圆 + N 个节点圆均匀分布在环上。如需节点间箭头，可后续叠加连接器。节点字号默认自适应。"""
    if not items:
        return []
    items = _cap_items(items, max(3, int((2 * math.pi * r) // (node * 0.95))))
    n = len(items); out = []
    center_node = node * 1.6
    min_r = center_node / 2 + node / 2 + 0.14
    r = max(r, min_r)
    ring = slide.shapes.add_shape(MSO_SHAPE.OVAL, IN(cx - r), IN(cy - r), IN(2 * r), IN(2 * r))
    ring.fill.background(); ring.line.color.rgb = RGBColor.from_string(_ramp(palette, 2, 5)); ring.line.width = Pt(2.5)
    ring.shadow.inherit = False; out.append(ring)
    cf = _ramp(palette, 4, 5)
    c = _shape(slide, MSO_SHAPE.OVAL, cx - center_node / 2, cy - center_node / 2, center_node, center_node, cf)
    _label(c, center_text, sz=_auto_label_size(center_text, center_node, center_node, max_pt=24), color=_contrast(cf)); out.append(c)
    for i, it in enumerate(items):
        ang = -math.pi / 2 + 2 * math.pi * i / n
        nx = cx + r * math.cos(ang) - node / 2
        ny = cy + r * math.sin(ang) - node / 2
        fill = _ramp(palette, i, n)
        sp = _shape(slide, MSO_SHAPE.OVAL, nx, ny, node, node, fill)
        _label(sp, it, sz=sz, color=_contrast(fill))
        out.append(sp)
    return out

# ---------------------------------------------------------------- 六边形蜂巢
def honeycomb(slide, items, x=1.2, y=1.9, size=1.7, cols=4, palette=BLUE, sz=MIN_FONT_PT):
    """蜂巢式六边形网格，适合放并列的能力/模块。正六边形按 0.75w / 0.866w 错位铺排。"""
    if not items:
        return []
    items = _cap_items(items, max(1, cols * max(1, int(4.9 // (size * 0.82)))))
    n = len(items); out = []
    w = size; h = w * 0.8660254
    dx = w * 0.75; dy = h
    for i, it in enumerate(items):
        c = i % cols; rrow = i // cols
        px = x + c * dx + (dx / 2 if (rrow % 2 and cols > 1) else 0)
        py = y + rrow * dy
        fill = _ramp(palette, i, n)
        sp = _shape(slide, MSO_SHAPE.HEXAGON, px, py, w, h, fill)
        _label(sp, it, sz=sz, color=_contrast(fill))
        out.append(sp)
    return out

# ---------------------------------------------------------------- 里程碑时间轴 / 路线图
def timeline(slide, milestones, x=0.8, y=3.6, w=12.0, palette=BLUE, sz=MIN_FONT_PT, alt=True):
    """横向里程碑时间轴：一条主箭头 + N 个节点圆，文字上下交错。
    milestones = [(时间, 事件), ...]。文字框宽度随密度自动收缩，节点多也不挤。"""
    if not milestones:
        return []
    milestones = _cap_items(milestones, max(2, int(w // 1.35)))
    n = len(milestones); out = []
    bar = _shape(slide, MSO_SHAPE.RIGHT_ARROW, x, y, w, 0.5, _ramp(palette, 3, 5))
    out.append(bar)
    slot = (w - 0.9) / n; tw = max(1.2, min(2.4, slot - 0.18))
    for i, milestone in enumerate(milestones):
        if isinstance(milestone, (tuple, list)):
            when = milestone[0] if len(milestone) > 0 else f"M{i + 1}"
            what = milestone[1] if len(milestone) > 1 else ""
        else:
            when, what = f"M{i + 1}", str(milestone)
        nx = x + slot * (i + 0.5)
        fill = _ramp(palette, i, n)
        dot = _shape(slide, MSO_SHAPE.OVAL, nx, y - 0.12, 0.74, 0.74, fill)
        _label(dot, str(i + 1), sz=sz, color=_contrast(fill))
        out.append(dot)
        up = (i % 2 == 0) or not alt
        ty = y - 1.15 if up else y + 0.85
        out.append(_textbox(slide, nx + 0.37 - tw / 2, ty, tw, 1.05, f"{when}\n{what}", sz=sz,
                            color=INK, anchor=MSO_ANCHOR.BOTTOM if up else MSO_ANCHOR.TOP))
    return out

# ---------------------------------------------------------------- 中心放射
def _edge_point(cx, cy, tx, ty, rx, ry, pad=0.05):
    """从中心指向目标方向，返回椭圆/矩形近似边界点，避免连接线穿过文字区。"""
    dx, dy = tx - cx, ty - cy
    if dx == 0 and dy == 0:
        return cx, cy
    scale = 1.0 / max(abs(dx) / max(rx - pad, 0.01), abs(dy) / max(ry - pad, 0.01))
    return cx + dx * scale, cy + dy * scale

def radial(slide, center, items, cx=6.67, cy=4.0, r=2.45, node_w=2.3, node_h=0.92, palette=BLUE, sz=None):
    """一个中心 + N 个放射节点。先画中心到节点中心的线，再把形状盖在线上。"""
    if not items:
        return []
    items = _cap_items(items, max(3, int((2 * math.pi * r) // (max(node_w, node_h) * 0.90))))
    n = len(items); nodes = []; conns = []
    cf = _ramp(palette, 4, 5)
    center_r = max(0.72, min(1.05, r * 0.58))
    for i, it in enumerate(items):
        ang = -math.pi / 2 + 2 * math.pi * i / n
        ux, uy = math.cos(ang), math.sin(ang)
        support = node_w / 2 * abs(ux) + node_h / 2 * abs(uy)
        dist = max(r, center_r + support + 0.14)
        nx = cx + dist * ux - node_w / 2
        ny = cy + dist * uy - node_h / 2
        nodes.append((i, it, nx, ny))
        conn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, IN(cx), IN(cy), IN(nx + node_w / 2), IN(ny + node_h / 2))
        conn.line.color.rgb = RGBColor.from_string(_ramp(palette, 1, 5)); conn.line.width = Pt(1.5); conn.shadow.inherit = False
        conns.append(conn)

    c = _shape(slide, MSO_SHAPE.OVAL, cx - center_r, cy - center_r, center_r * 2, center_r * 2, cf)
    _label(c, center, color=_contrast(cf))

    out = [c]
    for conn, (i, it, nx, ny) in zip(conns, nodes):
        fill = _ramp(palette, i, n)
        sp = _shape(slide, _node_kind(), nx, ny, node_w, node_h, fill)
        _label(sp, it, sz=sz, color=_contrast(fill))
        out.extend([conn, sp])
    return out

# ---------------------------------------------------------------- 2×2 四象限
def matrix2x2(slide, quadrants, x=2.4, y=1.7, w=8.6, h=4.5, palette=BLUE, x_axis=None, y_axis=None):
    """2×2 四象限 / SWOT。quadrants = [(标题, 正文)] × 4，顺序 左上 右上 左下 右下。
    带中心十字线和坐标轴标签。x_axis/y_axis = (低端词, 高端词)。底色随 palette。"""
    quadrants = list(quadrants)[:4] + [("", "")] * max(0, 4 - len(quadrants))
    gap = 0.12; cw = (w - gap) / 2; ch = (h - gap) / 2
    pos = [(x, y), (x + cw + gap, y), (x, y + ch + gap), (x + cw + gap, y + ch + gap)]
    fills = [_ramp(palette, k, 5) for k in (0, 1, 1, 2)]
    out = []
    for i, q in enumerate(quadrants):
        if isinstance(q, (tuple, list)):
            title, body = (q[0] if len(q) > 0 else ""), (q[1] if len(q) > 1 else "")
        else:
            title, body = q, ""
        px, py = pos[i]; fill = fills[i]; tc = _contrast(fill)
        cell = _shape(slide, _node_kind(), px, py, cw, ch, fill)
        tf = cell.text_frame; tf.word_wrap = True; tf.vertical_anchor = MSO_ANCHOR.TOP
        for m in ("margin_left", "margin_right", "margin_top", "margin_bottom"): setattr(tf, m, IN(0.14))
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.LEFT
        r = p.add_run(); r.text = title; _font(r, 15, tc, True)
        if body:
            p2 = tf.add_paragraph(); p2.alignment = PP_ALIGN.LEFT
            r2 = p2.add_run(); r2.text = body; _font(r2, MIN_FONT_PT, tc, False)
        out.append(cell)
    midx, midy = x + cw + gap / 2, y + ch + gap / 2
    v = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, IN(midx), IN(y - 0.18), IN(midx), IN(y + h + 0.18))
    hl = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, IN(x - 0.18), IN(midy), IN(x + w + 0.18), IN(midy))
    for ln in (v, hl):
        ln.line.color.rgb = RGBColor.from_string(_ramp(palette, 4, 5)); ln.line.width = Pt(1.5); ln.shadow.inherit = False
        out.append(ln)
    if x_axis:
        out.append(_textbox(slide, x, y + h + 0.05, cw, 0.38, x_axis[0], sz=MIN_FONT_PT, align=PP_ALIGN.CENTER))
        out.append(_textbox(slide, x + cw + gap, y + h + 0.05, cw, 0.38, x_axis[1], sz=MIN_FONT_PT, align=PP_ALIGN.CENTER))
    if y_axis:
        out.append(_textbox(slide, x - 1.25, y, 1.1, ch, y_axis[1], sz=MIN_FONT_PT, align=PP_ALIGN.RIGHT))
        out.append(_textbox(slide, x - 1.25, y + ch + gap, 1.1, ch, y_axis[0], sz=MIN_FONT_PT, align=PP_ALIGN.RIGHT))
    return out

# ---------------------------------------------------------------- 左右对比
def comparison(slide, left, right, x=1.3, y=1.7, w=10.7, h=4.6, palette=BLUE, vs="VS"):
    """左右两栏对比。left / right = (标题, [要点, ...])。中间一个 VS 圆。底色随 palette。"""
    gap = 1.0; cw = (w - gap) / 2; out = []
    card_fill = palette[0]; tc = _contrast(card_fill)
    for side, (col, cx0) in enumerate([(left, x), (right, x + cw + gap)]):
        accent = _ramp(palette, 4, 5) if side == 0 else _ramp(palette, 3, 5)
        title, points = col
        points = _cap_items(points, max(2, int((h - 1.05) // 0.44)))
        head = _shape(slide, MSO_SHAPE.RECTANGLE, cx0, y, cw, 0.62, accent)
        _label(head, title, color=_contrast(accent)); out.append(head)
        card, mats = _surface(slide, MSO_SHAPE.RECTANGLE, cx0, y + 0.74, cw, h - 0.74, SURFACE, line=STROKE)
        out.extend(mats)
        out.append(_hairline(slide, cx0 + 0.08, y + 0.82, cw - 0.16, fill=HILITE))
        tf = card.text_frame; tf.word_wrap = True; tf.vertical_anchor = MSO_ANCHOR.TOP
        for m in ("margin_left", "margin_right", "margin_top", "margin_bottom"): setattr(tf, m, IN(0.2))
        for j, pt in enumerate(points):
            p = tf.paragraphs[0] if j == 0 else tf.add_paragraph(); p.alignment = PP_ALIGN.LEFT; p.space_after = Pt(6)
            r = p.add_run(); r.text = "· " + pt; _font(r, MIN_FONT_PT, tc, False)
    vsc = _shape(slide, MSO_SHAPE.OVAL, x + cw + gap / 2 - 0.42, y + h / 2 - 0.42, 0.84, 0.84, CORAL)
    _label(vsc, vs, sz=15, color="FFFFFF"); out.append(vsc)
    return out

# ---------------------------------------------------------------- 分层架构
def layered_architecture(slide, layers, x=0.9, y=1.2, w=11.5, h=4.9, palette=BLUE, title_w=1.55):
    """分层架构图。layers = [(层名, [模块, ...]), ...]，每层左侧标签 + 右侧模块卡片。"""
    if not layers:
        return []
    layers = _cap_items(layers, max(4, int(h // 0.58)))
    rows = len(layers); gap = 0.12
    row_h = (h - gap * (rows - 1)) / rows
    out = []
    for i, layer in enumerate(layers):
        name, modules = layer if isinstance(layer, (tuple, list)) else (str(layer), [])
        modules = list(modules) if modules else [""]
        max_modules = max(1, int((w - title_w - 0.44) // 0.86))
        modules = _cap_items(modules, max_modules)
        yy = y + i * (row_h + gap)
        fill = _ramp(palette, i, rows)
        label = _shape(slide, _node_kind(), x, yy, title_w, row_h, fill)
        _label(label, name, sz=_auto_label_size(name, title_w, row_h, max_pt=20), color=_contrast(fill))
        out.append(label)

        area_x = x + title_w + 0.16
        area_w = w - title_w - 0.16
        bg = _shape(slide, MSO_SHAPE.RECTANGLE, area_x, yy, area_w, row_h, SURFACE_ALT, line=STROKE)
        out.append(bg)
        out.append(_hairline(slide, area_x + 0.08, yy + 0.06, area_w - 0.16, fill=HILITE))
        card_gap = 0.10
        card_w = (area_w - 0.28 - card_gap * (len(modules) - 1)) / len(modules)
        card_h = min(0.62, row_h - 0.22)
        card_y = yy + (row_h - card_h) / 2
        for j, module in enumerate(modules):
            card_x = area_x + 0.14 + j * (card_w + card_gap)
            card = _shape(slide, MSO_SHAPE.RECTANGLE, card_x, card_y, card_w, card_h, HILITE, line=STROKE)
            out.append(_shape(slide, MSO_SHAPE.RECTANGLE, card_x, card_y, card_w, 0.04, fill))
            _label(card, module, sz=MIN_FONT_PT, color=INK, bold=True)
            out.append(card)
    return out

# ---------------------------------------------------------------- 泳道流程
def swimlane_process(slide, lanes, steps, x=0.7, y=1.2, w=12.0, h=4.9, palette=BLUE):
    """泳道流程。lanes 是泳道名列表；steps = [(泳道序号, 文本), ...]，按顺序横向排。"""
    if not lanes or not steps:
        return []
    max_lanes = max(1, int((h + 0.08) // (0.82 + 0.08)))
    if len(lanes) > max_lanes:
        kept_lanes = list(lanes[: max_lanes - 1]) + [f"其余{len(lanes) - max_lanes + 1}组"]
        remap_last = len(kept_lanes) - 1
        remapped = []
        for item in steps:
            lane_idx, text = item if isinstance(item, (tuple, list)) else (0, str(item))
            lane_idx = int(lane_idx)
            remapped.append((lane_idx if lane_idx < max_lanes - 1 else remap_last, text))
        lanes, steps = kept_lanes, remapped
    lane_count = len(lanes); step_count = len(steps)
    label_w = 1.45; gap = 0.08
    lane_h = (h - gap * (lane_count - 1)) / lane_count
    min_step_w = 0.72
    max_steps = max(1, int((w - label_w - 0.35) // min_step_w))
    if step_count > max_steps:
        hidden = step_count - max_steps + 1
        steps = list(steps[: max_steps - 1]) + [(0, f"其余 {hidden} 步")]
        step_count = len(steps)
    step_w = (w - label_w - 0.35) / step_count
    out = []
    for i, lane in enumerate(lanes):
        yy = y + i * (lane_h + gap)
        fill = _ramp(palette, i, lane_count)
        label = _shape(slide, _node_kind(), x, yy, label_w, lane_h, fill)
        _label(label, lane, sz=_auto_label_size(lane, label_w, lane_h, max_pt=22), color=_contrast(fill))
        out.append(label)
        band = _shape(slide, _node_kind(), x + label_w + 0.10, yy, w - label_w - 0.10, lane_h, palette[0], line="D9E6F7")
        out.append(band)

    placed = []
    for j, item in enumerate(steps):
        lane_idx, text = item if isinstance(item, (tuple, list)) else (0, str(item))
        lane_idx = max(0, min(lane_count - 1, int(lane_idx)))
        yy = y + lane_idx * (lane_h + gap)
        cx0 = x + label_w + 0.22 + j * step_w
        card_h = min(0.62, lane_h - 0.20)
        card_y = yy + (lane_h - card_h) / 2
        placed.append((j, text, cx0, card_y, step_w - 0.14, card_h))

    centers = [(cx0 + cw / 2, cy + ch / 2) for _, _, cx0, cy, cw, ch in placed]
    for prev_center, center in zip(centers, centers[1:]):
        conn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, IN(prev_center[0]), IN(prev_center[1]), IN(center[0]), IN(center[1]))
        conn.line.color.rgb = RGBColor.from_string(_ramp(palette, 3, 5)); conn.line.width = Pt(1.3); conn.shadow.inherit = False
        out.append(conn)

    for j, text, cx0, card_y, card_w, card_h in placed:
        fill = _ramp(palette, j, step_count)
        card = _shape(slide, _node_kind(), cx0, card_y, card_w, card_h, fill)
        _label(card, text, sz=MIN_FONT_PT, color=_contrast(fill))
        out.append(card)
    return out

# ---------------------------------------------------------------- 阶段路线卡
def stage_roadmap(slide, stages, x=0.7, y=1.8, w=12.0, h=3.6, palette=BLUE):
    """阶段路线卡。stages = [(阶段, 标题, 说明), ...]，上方阶段圆点 + 下方卡片。"""
    if not stages:
        return []
    max_stages = max(2, int(w // 1.75))
    if len(stages) > max_stages:
        hidden = len(stages) - max_stages + 1
        stages = list(stages[: max_stages - 1]) + [(f"+{hidden}", f"其余 {hidden} 项", "已自动合并，避免阶段卡过窄")]
    n = len(stages); out = []
    rail_y = y + 0.55
    rail = _shape(slide, MSO_SHAPE.RIGHT_ARROW, x, rail_y, w, 0.34, _ramp(palette, 3, 5))
    _arrow_adjust(rail, MSO_SHAPE.RIGHT_ARROW)
    out.append(rail)
    slot = w / n
    card_h = h - 1.35
    for i, stage in enumerate(stages):
        if isinstance(stage, (tuple, list)):
            when = stage[0] if len(stage) > 0 else f"S{i + 1}"
            title = stage[1] if len(stage) > 1 else ""
            body = stage[2] if len(stage) > 2 else ""
        else:
            when, title, body = f"S{i + 1}", str(stage), ""
        cx0 = x + slot * (i + 0.5)
        fill = _ramp(palette, i, n)
        dot_size = 0.86
        dot = _shape(slide, MSO_SHAPE.OVAL, cx0 - dot_size / 2, rail_y - 0.25, dot_size, dot_size, fill)
        _label(dot, when, sz=_auto_label_size(when, dot_size, dot_size, max_pt=18), color=_contrast(fill))
        out.append(dot)
        card_w = max(1.55, min(2.55, slot - 0.16))
        card_x = cx0 - card_w / 2
        card, mats = _surface(slide, MSO_SHAPE.RECTANGLE, card_x, y + 1.35, card_w, card_h, SURFACE, line=STROKE)
        out.extend(mats)
        out.append(_shape(slide, MSO_SHAPE.RECTANGLE, card_x, y + 1.35, card_w, 0.06, fill))
        tf = card.text_frame; tf.word_wrap = True; tf.vertical_anchor = MSO_ANCHOR.TOP
        for m in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
            setattr(tf, m, IN(0.12))
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.LEFT
        r = p.add_run(); r.text = title; _font(r, _auto_label_size(title, card_w - 0.3, 0.5, max_pt=20), INK, True)
        if body:
            p2 = tf.add_paragraph(); p2.alignment = PP_ALIGN.LEFT
            r2 = p2.add_run(); r2.text = body; _font(r2, _auto_label_size(body, card_w - 0.3, card_h - 0.8, max_pt=16), INK, False)
    return out

# ---------------------------------------------------------------- KPI 指标卡
def kpi_cards(slide, metrics, x=0.7, y=1.8, w=12.0, h=2.4, palette=BLUE, cols=4):
    """KPI 指标卡。metrics = [{value, label, delta, sub}, ...]，突出大数字。"""
    if not metrics:
        return []
    gap = 0.14
    region = sl.Box("kpi", x, y, w, h, may_contain=True)
    labels = [str(m.get("label") or m.get("value") or f"KPI {i + 1}") for i, m in enumerate(metrics)]
    boxes = sl.adaptive_grid_boxes(labels, region, gap=gap, min_cell_w=1.85, min_cell_h=1.05, role="kpi", font_pt=16)
    out = []
    for i, box in enumerate(boxes):
        m = metrics[i] if i < len(metrics) and not box.name.startswith("其余 ") else {"value": box.name, "label": "自动合并", "sub": "请展开查看"}
        xx, yy, card_w, card_h = box.x, box.y, box.w, box.h
        fill = SURFACE
        accent = _ramp(palette, i, len(boxes))
        card, mats = _surface(slide, MSO_SHAPE.RECTANGLE, xx, yy, card_w, card_h, fill, lift=True)
        out.extend(mats)
        out.append(_hairline(slide, xx + 0.10, yy + 0.08, card_w - 0.20, fill=HILITE))
        bar = _shape(slide, MSO_SHAPE.RECTANGLE, xx, yy, 0.08, card_h, accent)
        out.append(bar)
        tf = card.text_frame; tf.word_wrap = True; tf.vertical_anchor = MSO_ANCHOR.TOP
        for margin in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
            setattr(tf, margin, IN(0.16))
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.LEFT
        r0 = p.add_run(); r0.text = str(m.get("value", "")); _font(r0, _auto_label_size(m.get("value", ""), card_w - 0.28, card_h * 0.50, base=26, max_pt=36), INK, True)
        p1 = tf.add_paragraph(); p1.alignment = PP_ALIGN.LEFT
        r1 = p1.add_run(); r1.text = str(m.get("label", "")); _font(r1, 18, INK, True)
        tail = "  ".join(str(m.get(k, "")) for k in ("delta", "sub") if m.get(k))
        if tail:
            p2 = tf.add_paragraph(); p2.alignment = PP_ALIGN.LEFT
            r2 = p2.add_run(); r2.text = tail; _font(r2, 16, _ramp(palette, 4, 5), False)
    return out

# ---------------------------------------------------------------- 鱼骨归因图
def fishbone(slide, problem, bones, x=0.8, y=1.4, w=11.7, h=4.8, palette=BLUE):
    """鱼骨图。problem 是右侧问题；bones = [(类别, [原因, ...]), ...]。"""
    if not bones:
        return []
    max_bones = max(2, int((w - 2.2) // 1.75))
    if len(bones) > max_bones:
        hidden = len(bones) - max_bones + 1
        bones = list(bones[: max_bones - 1]) + [(f"其余{hidden}类", [f"已合并 {hidden} 类原因"])]
    out = []
    spine_y = y + h / 2
    spine = _shape(slide, MSO_SHAPE.RIGHT_ARROW, x + 0.10, spine_y - 0.10, w - 1.80, 0.20, _ramp(palette, 3, 5))
    out.append(spine)
    head = _shape(slide, _node_kind(), x + w - 1.55, spine_y - 0.48, 1.55, 0.96, _ramp(palette, 4, 5))
    _label(head, problem, color=_contrast(_ramp(palette, 4, 5)))
    out.append(head)

    n = len(bones)
    usable = w - 2.75
    for i, bone in enumerate(bones):
        label, items = bone if isinstance(bone, (tuple, list)) else (str(bone), [])
        items = list(items) if items else []
        bx = x + 0.75 + usable * (i + 0.35) / max(n, 1)
        up = i % 2 == 0
        spread = min(max(h * 0.31, 1.05), 1.70)
        tip_y = spine_y - (spread + 0.10 * (i % 2)) if up else spine_y + (spread + 0.10 * (i % 2))
        conn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, IN(bx), IN(spine_y), IN(bx - 0.75), IN(tip_y))
        conn.line.color.rgb = RGBColor.from_string(_ramp(palette, i, n)); conn.line.width = Pt(1.5); conn.shadow.inherit = False
        out.append(conn)
        tag_y = tip_y - 0.48 if up else tip_y
        tag = _shape(slide, _node_kind(), bx - 1.48, tag_y, 1.72, 0.50, _ramp(palette, i, n))
        _label(tag, label, sz=MIN_FONT_PT, color=_contrast(_ramp(palette, i, n)))
        out.append(tag)
        item_limit = 2 if h >= 3.8 else 1
        visible_items = items[:item_limit]
        if len(items) > item_limit:
            visible_items = visible_items[: max(item_limit - 1, 0)] + [f"其余{len(items) - item_limit + 1}项"]
        for j, item in enumerate(visible_items):
            item_y = tag_y + 0.58 + j * 0.48 if up else tag_y - 0.54 - (len(visible_items) - 1 - j) * 0.48
            item_box, mats = _surface(
                slide,
                MSO_SHAPE.RECTANGLE,
                bx - 1.58,
                item_y,
                1.92,
                0.42,
                SURFACE,
                line=STROKE,
                lift=False,
            )
            out.extend(mats)
            out.append(_shape(slide, MSO_SHAPE.RECTANGLE, bx - 1.58, item_y, 0.05, 0.42, _ramp(palette, i, n)))
            _label(item_box, str(item), sz=MIN_FONT_PT, color=INK)
    return out

# ---------------------------------------------------------------- 甘特图
def gantt(slide, tasks, x=0.8, y=1.3, w=11.8, h=4.7, palette=BLUE):
    """甘特图。tasks = [{name, start, duration, group}, ...]，start/duration 用相对数值。"""
    if not tasks:
        return []
    out = []
    label_w = 2.0
    chart_x = x + label_w + 0.20
    chart_w = w - label_w - 0.20
    max_rows = max(1, int((h + 0.08) // (0.52 + 0.08)))
    if len(tasks) > max_rows:
        hidden = len(tasks) - max_rows + 1
        kept = list(tasks[: max_rows - 1])
        starts = [float(t.get("start", 0)) for t in tasks]
        ends = [float(t.get("start", 0)) + float(t.get("duration", 1)) for t in tasks]
        kept.append({"name": f"其余 {hidden} 项", "start": min(starts), "duration": max(ends) - min(starts), "group": "汇总"})
        tasks = kept
    max_end = max(float(t.get("start", 0)) + float(t.get("duration", 1)) for t in tasks)
    min_start = min(float(t.get("start", 0)) for t in tasks)
    span = max(max_end - min_start, 1)
    row_gap = 0.08
    row_h = (h - row_gap * (len(tasks) - 1)) / len(tasks)
    for i, task in enumerate(tasks):
        yy = y + i * (row_h + row_gap)
        band_fill = SURFACE if i % 2 == 0 else "FFFFFF"
        band = _shape(slide, MSO_SHAPE.RECTANGLE, x, yy, w, row_h, band_fill, line=STROKE)
        out.append(band)
        out.append(_shape(slide, MSO_SHAPE.RECTANGLE, chart_x, yy + row_h - 0.025, chart_w, 0.025, "E9F1F8"))
        out.append(_textbox(slide, x + 0.05, yy, label_w - 0.10, row_h, str(task.get("name", "")), sz=MIN_FONT_PT, color=INK, align=PP_ALIGN.LEFT))
        start = float(task.get("start", 0)); dur = max(float(task.get("duration", 1)), 0.05)
        bx = chart_x + (start - min_start) / span * chart_w
        bw = dur / span * chart_w
        fill = _ramp(palette, i, len(tasks))
        bar, mats = _surface(slide, MSO_SHAPE.RECTANGLE, bx, yy + row_h * 0.25, bw, row_h * 0.50, fill, lift=bw > 0.6)
        out.extend(mats[:-1])
        _label(bar, str(task.get("group", "")), sz=MIN_FONT_PT, color=_contrast(fill))
        out.append(bar)
    return out

# ---------------------------------------------------------------- 组织树 / 任务分解树
def org_tree(slide, root, x=0.7, y=1.1, w=12.0, h=4.9, palette=BLUE):
    """组织树 / WBS。root = {name, children:[...]}; 支持 2-3 层。"""
    if not root:
        return []
    levels = []
    current = [root]
    while current and len(levels) < 3:
        max_nodes = max(1, int(w // 0.82))
        if len(current) > max_nodes:
            current = list(current[: max_nodes - 1]) + [{"name": f"其余{len(current) - max_nodes + 1}项", "children": []}]
        levels.append(current)
        nxt = []
        for node in current:
            nxt.extend(node.get("children", []) if isinstance(node, dict) else [])
        current = nxt

    out = []
    row_gap = 0.45
    node_h = 0.58
    level_gap = (h - node_h * len(levels)) / max(len(levels) - 1, 1)
    centers_by_level = []
    for li, nodes in enumerate(levels):
        yy = y + li * (node_h + level_gap)
        count = len(nodes)
        node_w = min(2.25, (w - 0.18 * (count - 1)) / max(count, 1))
        total_w = node_w * count + 0.18 * (count - 1)
        start_x = x + (w - total_w) / 2
        centers = []
        for i, node in enumerate(nodes):
            name = node.get("name", str(node)) if isinstance(node, dict) else str(node)
            xx = start_x + i * (node_w + 0.18)
            fill = _ramp(palette, li, max(len(levels), 2))
            box = _shape(slide, _node_kind(), xx, yy, node_w, node_h, fill)
            _label(box, name, sz=MIN_FONT_PT, color=_contrast(fill))
            out.append(box)
            centers.append((xx + node_w / 2, yy + node_h / 2, node))
        centers_by_level.append(centers)

    for li in range(len(centers_by_level) - 1):
        parent_centers = centers_by_level[li]
        child_centers = centers_by_level[li + 1]
        child_idx = 0
        for px, py, parent in parent_centers:
            children = parent.get("children", []) if isinstance(parent, dict) else []
            for _ in children:
                if child_idx >= len(child_centers):
                    break
                cx2, cy2, _node = child_centers[child_idx]
                conn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, IN(px), IN(py + node_h / 2), IN(cx2), IN(cy2 - node_h / 2))
                conn.line.color.rgb = RGBColor.from_string(_ramp(palette, 2, 5)); conn.line.width = Pt(1.1); conn.shadow.inherit = False
                out.append(conn)
                child_idx += 1
    return out

# ---------------------------------------------------------------- 瀑布贡献图
def waterfall(slide, items, x=0.8, y=1.4, w=11.7, h=4.4, palette=BLUE):
    """瀑布贡献图。items = [{label, value, type}]，type 可为 total/increase/decrease。"""
    if not items:
        return []
    max_items = max(5, int(w // 0.90))
    if len(items) > max_items:
        hidden_items = list(items[max_items - 1:])
        hidden_value = sum(float(item.get("value", 0)) for item in hidden_items if item.get("type", "increase") != "total")
        items = list(items[: max_items - 1]) + [{"label": f"其余{len(hidden_items)}项", "value": hidden_value, "type": "increase"}]
    out = []
    values = []
    total = 0
    for item in items:
        typ = item.get("type", "increase")
        val = float(item.get("value", 0))
        start = 0 if typ == "total" else total
        end = val if typ == "total" else total + val
        values.extend([start, end])
        if typ == "total":
            total = val
        else:
            total = end
    lo, hi = min(values + [0]), max(values + [0])
    span = max(hi - lo, 1)
    base_y = y + h
    bar_w = w / len(items) * 0.58
    slot = w / len(items)
    total = 0
    last_top = None
    for i, item in enumerate(items):
        typ = item.get("type", "increase")
        val = float(item.get("value", 0))
        start = 0 if typ == "total" else total
        end = val if typ == "total" else total + val
        top_v, bot_v = max(start, end), min(start, end)
        bx = x + slot * (i + 0.5) - bar_w / 2
        by = base_y - (top_v - lo) / span * h
        bh = max(0.12, (top_v - bot_v) / span * h)
        fill = _ramp(palette, 4, 5) if typ == "total" else ("57C98A" if val >= 0 else CORAL)
        bar = _shape(slide, MSO_SHAPE.RECTANGLE, bx, by, bar_w, bh, fill)
        _label(bar, f"{val:g}", sz=MIN_FONT_PT, color=_contrast(fill))
        out.append(bar)
        out.append(_textbox(slide, bx - 0.20, base_y + 0.04, bar_w + 0.40, 0.34, str(item.get("label", "")), sz=MIN_FONT_PT, color=INK))
        top = by if end >= start else by + bh
        if last_top is not None:
            conn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, IN(x + slot * (i - 0.5) + bar_w / 2), IN(last_top), IN(bx), IN(top))
            conn.line.color.rgb = RGBColor.from_string("9AA8BA"); conn.line.width = Pt(1); conn.shadow.inherit = False
            out.append(conn)
        last_top = top
        total = end if typ != "total" else val
    return out

# ---------------------------------------------------------------- 支柱框架图
def pillars(slide, roof, columns, base=None, x=0.8, y=1.2, w=11.8, h=4.9, palette=BLUE):
    """战略支柱图。roof 是顶层目标；columns = [{title, items}]; base 是可选底座。"""
    if not columns:
        return []
    max_cols = max(2, int(w // 2.0))
    if len(columns) > max_cols:
        hidden = len(columns) - max_cols + 1
        columns = list(columns[: max_cols - 1]) + [{"title": f"其余{hidden}项", "items": ["已自动合并"]}]
    out = []
    roof_h = 0.72
    roof_fill = _ramp(palette, 4, 5)
    roof_shape = _poly(slide, [(x + 0.45, y), (x + w - 0.45, y), (x + w, y + roof_h), (x, y + roof_h)], roof_fill)
    _label(roof_shape, roof, color=_contrast(roof_fill))
    out.append(roof_shape)
    base_h = 0.52 if base else 0
    col_top = y + roof_h + 0.28
    col_h = h - roof_h - base_h - 0.50
    gap = 0.18
    col_w = (w - gap * (len(columns) - 1)) / len(columns)
    for i, col in enumerate(columns):
        title = col.get("title", "") if isinstance(col, dict) else str(col)
        items = col.get("items", []) if isinstance(col, dict) else []
        xx = x + i * (col_w + gap)
        fill = _ramp(palette, i, len(columns))
        pillar = _shape(slide, _node_kind(), xx, col_top, col_w, col_h, palette[0], line=fill)
        tf = pillar.text_frame; tf.word_wrap = True; tf.vertical_anchor = MSO_ANCHOR.TOP
        for margin in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
            setattr(tf, margin, IN(0.13))
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
        title_color = fill if _luminance(fill) < 0.55 else INK
        r = p.add_run(); r.text = title; _font(r, 16, title_color, True)
        max_items = 3 if col_h >= 1.55 else 2
        for item in items[:max_items]:
            pp = tf.add_paragraph(); pp.alignment = PP_ALIGN.LEFT
            rr = pp.add_run(); rr.text = "· " + str(item); _font(rr, MIN_FONT_PT, INK, False)
        out.append(pillar)
    if base:
        bf = _ramp(palette, 3, 5)
        base_shape = _shape(slide, _node_kind(), x, y + h - base_h, w, base_h, bf)
        _label(base_shape, base, sz=MIN_FONT_PT, color=_contrast(bf))
        out.append(base_shape)
    return out
