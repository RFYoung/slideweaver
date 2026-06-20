# -*- coding: utf-8 -*-
"""Build shape_cookbook_preview.png from editable PowerPoint shapes.

The preview uses a small grid layout instead of manual placement so changes to
one component do not silently collide with another component.
"""
from dataclasses import dataclass
from pathlib import Path
import shutil
import sys

from PIL import Image, ImageOps
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Pt

ASSET_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(ASSET_DIR))

import pptx_helpers as ph
import render_qa
import shape_cookbook as ck


@dataclass(frozen=True)
class Region:
    x: float
    y: float
    w: float
    h: float

    @property
    def cx(self):
        return self.x + self.w / 2

    @property
    def cy(self):
        return self.y + self.h / 2

    def inset(self, dx=0.0, dy=0.0):
        return Region(self.x + dx, self.y + dy, self.w - 2 * dx, self.h - 2 * dy)


class Layout:
    """Named regions on a 16:9 slide, with a simple overlap guard."""

    def __init__(self):
        self.regions = {}

    def add(self, name, x, y, w, h):
        r = Region(x, y, w, h)
        for other_name, other in self.regions.items():
            if _overlap(r, other):
                raise ValueError(f"region {name} overlaps {other_name}")
        self.regions[name] = r
        return r


def _overlap(a, b, gap=0.05):
    return not (
        a.x + a.w + gap <= b.x
        or b.x + b.w + gap <= a.x
        or a.y + a.h + gap <= b.y
        or b.y + b.h + gap <= a.y
    )


def _shape_box(shape):
    return Region(
        shape.left / 914400,
        shape.top / 914400,
        shape.width / 914400,
        shape.height / 914400,
    )


def _assert_no_overlap(label, shapes, gap=0.02):
    boxes = [(i, _shape_box(shape)) for i, shape in enumerate(shapes)]
    for i, a in boxes:
        for j, b in boxes:
            if j <= i:
                continue
            if _overlap(a, b, gap=gap):
                raise ValueError(f"{label} shape {i} overlaps shape {j}")


def _add_title(slide, text):
    box = slide.shapes.add_textbox(ck.IN(0.48), ck.IN(0.18), ck.IN(12.4), ck.IN(0.45))
    tf = box.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = ck.IN(0)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    r = p.add_run()
    r.text = text
    r.font.name = ck.FONT
    r.font.size = Pt(18)
    r.font.bold = True
    r.font.color.rgb = RGBColor.from_string(ck.INK)


def _new_slide(prs, title):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_title(slide, title)
    return slide


def _build_deck(path):
    prs = Presentation()
    prs.slide_width = ck.IN(13.333)
    prs.slide_height = ck.IN(7.5)

    s1 = _new_slide(prs, "shape_cookbook preview 1/6: process, hierarchy, timeline")
    l1 = Layout()
    flow = l1.add("flow", 0.55, 0.90, 5.65, 0.85)
    honey = l1.add("honeycomb", 7.65, 0.82, 4.70, 1.65)
    pyramid = l1.add("pyramid", 0.70, 2.65, 3.55, 2.35)
    funnel = l1.add("funnel", 4.75, 2.65, 3.25, 2.35)
    timeline = l1.add("timeline", 0.70, 5.45, 11.95, 1.40)

    ck.chevron_process(s1, ["立项", "研发", "验证", "上线"], flow.x, flow.y, flow.w, flow.h, ck.GREEN)
    ck.honeycomb(s1, ["数据", "模型", "流程", "质检", "看板", "复盘"], honey.x, honey.y, 1.10, 3, ck.GREEN)
    ck.pyramid(s1, ["决策", "运营", "执行", "感知"], pyramid.x, pyramid.y, pyramid.w, pyramid.h, ck.GREEN)
    ck.funnel(s1, ["线索", "筛选", "验证", "交付"], funnel.x, funnel.y, funnel.w, funnel.h, ck.BLUE)
    ck.timeline(
        s1,
        [("Q1", "需求澄清"), ("Q2", "原型验证"), ("Q3", "小试迭代"), ("Q4", "上线复盘")],
        timeline.x,
        timeline.y + 0.35,
        timeline.w,
        ck.GREEN,
    )

    s2 = _new_slide(prs, "shape_cookbook preview 2/6: relationships, matrix, comparison")
    l2 = Layout()
    radial = l2.add("radial", 0.65, 0.95, 5.35, 3.55)
    cycle = l2.add("cycle", 7.15, 0.95, 5.10, 3.55)
    matrix = l2.add("matrix", 0.75, 5.05, 5.25, 1.85)
    comp = l2.add("comparison", 6.75, 5.05, 5.85, 1.85)

    radial_shapes = ck.radial(
        s2,
        "多语召回",
        ["中文论文", "英文报告", "专利材料", "项目文档"],
        radial.cx,
        radial.cy,
        1.35,
        1.70,
        0.78,
        ck.GREEN,
    )
    _assert_no_overlap("radial center/nodes", [radial_shapes[0]] + radial_shapes[2::2])
    cycle_shapes = ck.cycle(
        s2,
        ["分块输出", "审文本", "看版面", "定级"],
        cycle.cx,
        cycle.cy,
        1.18,
        1.02,
        "质检循环",
        ck.BLUE,
    )
    _assert_no_overlap("cycle center/nodes", cycle_shapes[1:])
    ck.matrix2x2(
        s2,
        [("优势", "标准统一"), ("风险", "样本不足"), ("机会", "横向扩展"), ("动作", "先做闭环")],
        matrix.x,
        matrix.y,
        matrix.w,
        matrix.h,
        ck.GREEN,
    )
    ck.comparison(
        s2,
        ("现状", ["手工汇总", "标准不一"]),
        ("目标", ["原生对象", "自动校验"]),
        comp.x,
        comp.y,
        comp.w,
        comp.h,
        ck.BLUE,
        "VS",
    )

    s3 = _new_slide(prs, "shape_cookbook preview 3/6: architecture, swimlane, roadmap")
    l3 = Layout()
    arch = l3.add("architecture", 0.65, 0.95, 5.65, 3.10)
    swim = l3.add("swimlane", 6.85, 0.95, 5.85, 3.10)
    road = l3.add("roadmap", 0.75, 4.70, 11.85, 2.10)

    ck.layered_architecture(
        s3,
        [
            ("应用层", ["门户", "看板", "报告"]),
            ("服务层", ["检索", "质检", "编排"]),
            ("模型层", ["LLM", "视觉", "向量"]),
            ("数据层", ["文档", "表格", "日志"]),
        ],
        arch.x,
        arch.y,
        arch.w,
        arch.h,
        ck.GREEN,
    )
    ck.swimlane_process(
        s3,
        ["业务", "算法", "交付"],
        [(0, "提出需求"), (1, "建模验证"), (1, "模型评审"), (2, "上线交付")],
        swim.x,
        swim.y,
        swim.w,
        swim.h,
        ck.BLUE,
    )
    ck.stage_roadmap(
        s3,
        [
            ("M1", "样本整理", "统一标准"),
            ("M2", "原型验证", "跑通闭环"),
            ("M3", "小试迭代", "补齐边界"),
            ("M4", "汇报交付", "复查全稿"),
        ],
        road.x,
        road.y,
        road.w,
        road.h,
        ck.GREEN,
    )

    s4 = _new_slide(prs, "shape_cookbook preview 4/6: kpi and gantt")
    l4 = Layout()
    kpi = l4.add("kpi", 0.65, 0.95, 12.00, 1.95)
    gantt = l4.add("gantt", 0.75, 3.45, 11.75, 2.80)

    ck.kpi_cards(
        s4,
        [
            {"value": "95.5%", "label": "总准确率", "delta": "+16.0"},
            {"value": "156", "label": "验证样本", "sub": "13 类"},
            {"value": "4.2h", "label": "处理时长", "delta": "-31%"},
            {"value": "28", "label": "待复查项", "sub": "6 项高优先级"},
        ],
        kpi.x,
        kpi.y,
        kpi.w,
        kpi.h,
        ck.GREEN,
        cols=4,
    )
    ck.gantt(
        s4,
        [
            {"name": "样本整理", "start": 0, "duration": 2, "group": "M1"},
            {"name": "模型验证", "start": 1, "duration": 3, "group": "M2"},
            {"name": "小试迭代", "start": 3, "duration": 2, "group": "M3"},
            {"name": "汇报复查", "start": 5, "duration": 1.5, "group": "M4"},
        ],
        gantt.x,
        gantt.y,
        gantt.w,
        gantt.h,
        ck.GREEN,
    )

    s5 = _new_slide(prs, "shape_cookbook preview 5/6: fishbone")
    bone = Layout().add("fishbone", 0.80, 0.95, 11.70, 5.70)
    ck.fishbone(
        s5,
        "延期风险",
        [
            ("数据", ["样本不足", "标注偏差"]),
            ("模型", ["召回波动", "阈值未定"]),
            ("流程", ["评审滞后", "交接不稳"]),
            ("资源", ["算力排队", "人员冲突"]),
            ("验收", ["边界不清", "反馈滞后"]),
        ],
        bone.x,
        bone.y,
        bone.w,
        bone.h,
        ck.BLUE,
    )

    s6 = _new_slide(prs, "shape_cookbook preview 6/6: tree, waterfall, pillars")
    l6 = Layout()
    tree = l6.add("tree", 0.70, 0.95, 5.70, 2.65)
    water = l6.add("waterfall", 6.95, 0.95, 5.45, 2.65)
    pillars = l6.add("pillars", 0.80, 4.05, 11.65, 2.70)

    ck.org_tree(
        s6,
        {
            "name": "总目标",
            "children": [
                {"name": "数据", "children": [{"name": "采集"}, {"name": "清洗"}]},
                {"name": "模型", "children": [{"name": "训练"}, {"name": "评测"}]},
                {"name": "交付", "children": [{"name": "部署"}, {"name": "复查"}]},
            ],
        },
        tree.x,
        tree.y,
        tree.w,
        tree.h,
        ck.GREEN,
    )
    ck.waterfall(
        s6,
        [
            {"label": "期初", "value": 80, "type": "total"},
            {"label": "新增", "value": 24, "type": "increase"},
            {"label": "损失", "value": -10, "type": "decrease"},
            {"label": "优化", "value": 18, "type": "increase"},
            {"label": "结果", "value": 112, "type": "total"},
        ],
        water.x,
        water.y,
        water.w,
        water.h,
        ck.BLUE,
    )
    ck.pillars(
        s6,
        "项目推进框架",
        [
            {"title": "数据", "items": ["样本", "标签"]},
            {"title": "模型", "items": ["训练", "评测"]},
            {"title": "工程", "items": ["部署", "监控"]},
            {"title": "汇报", "items": ["图表", "复查"]},
        ],
        "制度 / 人员 / 资源保障",
        pillars.x,
        pillars.y,
        pillars.w,
        pillars.h,
        ck.GREEN,
    )

    ph.enforce_min_font_size(prs, 14)
    small = ph.small_text_report(prs, 14)
    if small:
        raise RuntimeError(f"small text remains: {small}")
    prs.save(path)


def _stitch(exported, out_png):
    images = [Image.open(p).convert("RGB") for p in exported]
    width = max(i.width for i in images)
    gap = 24
    height = sum(i.height for i in images) + gap * (len(images) - 1)
    sheet = Image.new("RGB", (width, height), "white")
    y = 0
    for img in images:
        padded = ImageOps.pad(img, (width, img.height), color="white")
        sheet.paste(padded, (0, y))
        y += img.height + gap
    sheet.save(out_png)


def main():
    tmp_pptx = ASSET_DIR / "_shape_cookbook_preview_tmp.pptx"
    tmp_dir = ASSET_DIR / "_shape_cookbook_preview_tmp"
    out_png = ASSET_DIR / "shape_cookbook_preview.png"
    qa_csv = ASSET_DIR / "shape_cookbook_preview_qa.csv"

    if tmp_dir.exists():
        shutil.rmtree(tmp_dir)
    tmp_dir.mkdir()
    try:
        _build_deck(tmp_pptx)
        exported = ph.export_png(str(tmp_pptx), str(tmp_dir), [1, 2, 3, 4, 5, 6], width=1600)
        qa_rows = render_qa.qa_deck(exported)
        for i, row in enumerate(qa_rows, 1):
            row.path = f"slide{i:02d}"
        render_qa.write_report(qa_rows, qa_csv)
        _stitch(exported, out_png)
    finally:
        tmp_pptx.unlink(missing_ok=True)
        shutil.rmtree(tmp_dir, ignore_errors=True)
    print(out_png)


if __name__ == "__main__":
    main()
