---
name: slideweaver
description: 新建、编写、精简、重排、打磨学术 PPT，适合论文汇报、答辩、组会、开题/中期检查、学术报告、基金与项目申报、poster。Use when the agent needs to create a new PowerPoint deck, edit an existing deck in place, polish narrative, rebuild layouts with native editable objects, use a bundled open-source icon library, generate diagrams with programmatic slide plans, python-pptx, OOXML or COM helpers, enforce readable typography, render/inspect slides, verify data, or fix PPT text, tables, charts, icons, images, and spacing. Self-contained: no third-party templates — decks are built programmatically with python-pptx + layout solver + shape cookbook.
---

# 学术 PPT 新建与打磨

目标：新建或就地修改 `.pptx`。交付前确认这几点：关键数字有出处，句子主谓宾完整，新页面沿用统一字体、配色和层级，表格图表是 PowerPoint 原生对象，正文不低于 14pt，页面没有右下角空洞或大块留白。

所有页面使用 `python-pptx` + 布局求解（`smart_layout.py`、`deck_program.py`）+ 形状库（`shape_cookbook.py`）程序化生成，图标用自带开源 SVG 库。

环境默认 Windows + PowerShell，已装 `python-pptx`、PyMuPDF、pywin32，本机有 PowerPoint。渲染、插入 SVG 都走 `assets/pptx_helpers.py` 里的 COM 封装。`python-pptx` 只是写入器，不是排版系统；复杂页面先用结构化 slide plan、布局求解、OOXML/COM 确定几何关系，再写入可编辑 PPT 对象。

自包含原则：优先用本 skill 自带脚本、形状库、开源图标库（submodule）和本地图片。网络素材只作补充，不能成为硬依赖。凡是外部引入的图片、图标或数据，都要存到当前工作目录或写进 manifest，注明从哪来、为什么用，方便下次离线复查。

## 1. 硬规则

1. 有现成文件时，仅修改用户当前操作的文件。不要另存新文件，不要从旧稿重新复制覆盖用户重排。
2. 数字必须可追溯。查不到出处就标问号、删掉或说明待核验，不得编造或沿用未经核验的旧数据。
3. 所有内容字号不低于 14pt。放不下时先精简内容、条目；还不行就换更大的容器或换版式。不要缩小字号硬塞。
4. 优先使用 PowerPoint 原生对象：文本、列表、表格、图表、形状、SVG 图标。不将本可以编辑内容转为截图。
5. 文本应嵌入形状、表格单元格或图表标签。除坐标轴标签、必要图注和独立说明外，不在图形上额外叠加浮空文本框。
6. 复杂图形先做自适应布局，再画 PPT，不要手写坐标硬堆形状。组件要能自动换网格、换方向，放不下时合并或拆页，并查文本是否溢出、形状是否重叠、连线是否压字。
7. 新建、重排或重做复杂页时优先写本地程序。先生成 `SlidePlan` / 布局计划 / 构图脚本，再输出 PPT；不要依赖一次性提示词和人工坐标凑页面。
8. 密集表格摘要化后必须重建页面主体。不要只清空旧表格的若干行；要删减列、重建真实行数的原生表格，并同步放大、居中、下接结论卡或改成卡片/图表，避免留下空壳和大块无效留白。
9. 图标优先用自带开源 SVG 库（`assets/icons/` 下的线性图标集）。同页要用多个图标，就挑风格接近的同一套；自带库没有合适的，才用 Iconify 等网络源补缺，下载的 SVG 存到本地。
10. 新建或重排 deck 时主动考虑图片。纯形状页连续出现 3 页以上，必须检查是否能用照片、截图、示意图、实验图平衡死板感。外部图片仅作补缺；选中的图片要复制或下载到本地，并记录来源和许可。
11. 不默认添加“总结/收束”底栏。禁止出现“一句话收束”“总结一句”等机械标签；只有页面复杂、确有必要帮助读者收拢信息时，才加结论句，且不得配无意义图标和装饰条。
12. 篇幅较多时必须分节。8 页以上建议设置章节页或章节导航；12 页以上必须有清晰分节、页码或进度线。
13. 每轮修改后必须通过 helper 导出 PDF/PNG 并逐页比对。交付前须完成机器检查。
14. COM 操作用 helper：`render_pdf`、`export_png`、`clone_slides_com`、`clone_shape_com`、`add_svg_com`。不要手写 win32com。
15. 禁止“圆角矩形卡片 + 贴边色条”组合。不要拿圆角矩形（roundRect / `ROUNDED_RECTANGLE`，含 `adjustments` 圆角）当信息卡片底，再在边上贴左侧竖色条或顶部横色条。直角色条的角会戳出圆弧，视觉溢出，而且这种组合不是 Office 原生做法，看着廉价。要贴边色条，卡片底就用直角 `RECTANGLE`。圆角矩形只留给按钮、标签、胶囊、徽章这类小元件，不要当信息卡底。圆角卡要分区，用内部留白和弱分隔线，别贴边色块。
16. 最终交付的 `.pptx` 必须通过 PowerPoint 读写打开验证，发现损坏须当场重生成。`python-pptx` 和 `zipfile.testzip` 能写出并通过，但 PowerPoint 打开报损坏（`0x80070570` ERROR_FILE_CORRUPT，弹“是否修复”）的文件，只有读写打开才能发现。
- 验证用 `pptx_helpers.verify_opens_com(path)`（读写模式打开，返回 `ok=False` 即损坏）。注意 `render_pdf` / `export_png` 是只读打开，对软损坏不敏感，成功导出 PDF/PNG 不代表文件没坏，**不能替代** `verify_opens_com`。
- 图表内嵌的 xlsx 是损坏高发区：含图表的 deck 交付前再用 `pptx_helpers.verify_charts_com(path)` 确认图表未被“修复”删除（PowerPoint 识别图表数 = 文件 chart part 数）。
- 保存失败、验证打不开、仅含部分页的中间文件（`test_*`、`simple*`、`debug_*`、`sub*`、`*_ascii*`）必须删除；交付目录只留最终 `.pptx`、构建脚本、预览和 QA。
17. 字号要跟着框走，别小字配大空白。短标签调 `shape_cookbook._auto_label_size` 或 `deck_program._fit_size` 按框大小算字号（装满框 2/3 以上，14–22pt），不要写死 14pt 让大框空荡荡。
18. 新建图形和卡片必须走 `smart_layout.LayoutPlan` 或 `deck_program.SlidePlan`，不要在业务/页面生成脚本里裸调 `slide.shapes.add_shape` / `add_textbox` 传手算坐标。`python-pptx` 只是写入器，排版由布局求解层负责——绕过它就是让 LLM 自己算坐标，必然重叠、溢出、失衡。绘制层 helper（`deck_program.py`、`shape_cookbook.py`、`pptx_helpers.py`）内部用 `add_shape` 是实现细节，不在此列。

## 2. 标准工作流

先判断任务模式，再执行后续步骤：

- `create`：无现成文件，新建完整 deck。必须写结论骨架、锁定设计系统、规划缩略图节奏、全稿渲染 QA。
- `edit-in-place`：只改现有文件的少量页面。保留原 deck 视觉系统，渲染受影响页和全稿缩略图。
- `restructure`：重排、精简、重做多页。先抽取原稿结构和结论链，再重排证明对象。
- `polish-text`：只改文案。跳过图形重建，但仍须运行字号、截断和渲染检查。

1. 定位文件：有现成 `.pptx` 时，选择最近修改且用户正在迭代的文件；文件名含“副本”的通常是备份。没有现成文件时，新建 PPT，从空白 16:9 开始，用 profile 锁定设计系统。
2. 查看全貌：`dump_structure(prs)` 读取页面结构、字号谱和内联批注；`render_pdf()` 后用 `contact_sheet()` 拼缩略图。
3. 锁定设计系统：`deck_profile.build_deck_profile(prs)` 抽取字体、字号、颜色和安全框；新建对象优先从 profile 取色和字号。学术稿默认浅色背景、单一主色（深蓝或墨绿）、衬线/无衬线各一套。
4. 写结论骨架：`create` / `restructure` 先列每页一句结论、证明对象和数据来源。标题必须是结论，不是主题词。
5. 规划分节：8 页以上先定章节；每节要有角色（背景、方法、结果、讨论、计划、附录等），不能只按内容自然堆页。
6. 规划缩略图节奏：先安排 5-7 类宏观版式，避免连续三页都是标题 + 卡片网格；连续纯形状页要插入图片页、示意图页或图文混排页。
7. 规划素材：列出需要的图标和图片。图标先查 `icon_assets.search_local_icons(...)`；图片先查本地素材和用户文件；仍不足时再用网络补缺，选中后保存到本地并写入 source manifest。
8. 规划问题页：标出文字过多、留白不均、重叠、小字、需替换截图的内容与数据待核验的页面。
9. 改文案：先核对该领域的通用术语，再将长段压缩为 3-4 个完整要点。标题与导语应直述结论。
10. 重排或新建版式：新建时优先使用浅色背景、单一主色和 `shape_cookbook.py` 的版式函数，不从空白页凭空手绘坐标。
11. 原生化：截图中的表格、图表、流程图与指标卡，能重建的均需重建为原生对象。
12. 收尾：运行 `enforce_min_font_size(prs)`、`small_text_report(prs)`、`layout_overlap_report(...)`、`deck_profile.assert_profile_lock(...)`、`grep_text(...)`、`verify_opens_com(path)`、`verify_charts_com(path)`，渲染全稿，用 `render_qa.qa_deck(...)` 标出弱页，修完再复查受影响页。

## 3. 文案原则

- 一页只讲一个任务或发现。不要每页复述整套背景、架构和价值。
- 写完整短句，不堆碎词。列表项也必须能独立读懂，主谓宾齐全。
- 删冗余但不伤逻辑。套话、装饰角标、没说明的微小文字一律删；问题、方法、结果、统计范围这些要留。低于 10pt 又没说明的装饰文字直接删。
- 标题优先写结论，例如“主指标达到 0.86，超过考核要求”，不要只写“实验结果”。
- 结论句要自然写进标题、图注或正文。不要写“一句话收束”“本页小结”“总结一句”等标签；不要为了结论句在底部硬加装饰条。
- 使用学科通用术语。拿不准的词先查论文、综述或领域规范；仍不确定就保留用户原稿表述。
- 排除 AI 腔：删除空泛的排比句，限制加粗、括号和破折号，避开“赋能、闭环、关键杠杆、业界普遍认为”等空洞词。
- 学术场景：方法页交代清楚数据集、评测指标和对比基线；结果页给出数值，并标置信区间或显著性；引用走方括号上标或脚注，不要编文献。

## 4. 版式原则

- 每页都要有一个视觉焦点。最重要的结论或数字要最大、最显眼，其余内容退到第二层。
- 元素位置必须表达逻辑关系：相关元素靠近成组，并列内容等宽对齐，递进内容按左到右、上到下排列。
- 空白要均匀。调整元素后若出现右下角大空洞，必须放大主体、上移内容或重组为 2x2 填补版面。
- 颜色仅用于引导视线，不用于填补空白。同一种颜色全篇表达同一种含义；强调色一页最多一两处。
- 阴影、描边、渐变、深色底，一个容器只选一种；同级卡片一般不加阴影。
- 连接线不能压住文字。画放射、流程、四圆关系时，线只接形状边界；如果线穿过文字区，改端点或调整层级。
- 高级图形不要只追求“形状多”。先判断结构类型：流程、层级、关系、因果、矩阵、时序、分布、网络、地图；再选对应的组合方式和约束。
- 质感来自层级、留白、对比、局部强调和精确对齐。少用重描边、廉价阴影、默认圆角矩形和大面积渐变。
- 可编辑图形的质感优先用原生形状实现：浅色面板、弱分隔线、细强调条、白色高光线和低对比托底。不要用截图、位图阴影或复杂纹理替代可编辑对象。
- 同页同级容器只用一种材质语言，比如信息卡用轻托底、流程节点用实色、表格用弱网格，不要把几套材质混在一张图里。

## 5. 高级图形生成策略

先用“布局引擎”思路处理复杂图形，再用 PowerPoint 原生对象画出来。PPT 是最终交付格式，不是排版求解器。

程序化构建优先级：

1. 结构层：先写 Python 数据结构，明确每页的结论、区块、表格、图形节点、关系、素材和约束；推荐用 `deck_program.SlidePlan` 表达。
2. 求解层：用 `smart_layout.py`、HTML/CSS、TikZ、Graphviz、几何算法或自写布局函数求区域、网格、连线、避让和容量。
3. 绘制层：把求解结果转成 PPT 原生对象。`python-pptx` 能做的用 `python-pptx`；不能做的用 OOXML 直接改 XML 或走 COM helper。
4. 迭代层：每次输出后渲染 PNG/PDF，用 `render_qa` 和目检结果反推程序参数；不要在 PPT 里手工微调后失去可复现脚本。
5. 交付层：最终 `.pptx` 是交付物，构建脚本、source manifest、预览图和 QA 表是复查依据；复杂新建稿必须保留本地构建脚本。

推荐顺序：

1. 结构建模：把内容整理成节点、分组、边、阶段、泳道、层级、权重和注释。每个节点限制标题、正文、数值和状态，不直接拼成长句。
2. 版式求解：用 `assets/smart_layout.py` 生成自适应布局，先得到区域、网格、堆叠、连线端点和最小间距。
3. 自动调整：优先完整呈现；放不下时自动改行列、改堆叠、合并低优先级节点或生成“其余 N 项”摘要节点。只有单页已无合理表达空间时才拆页，不降低字号。
4. 机器检查：调用 `plan.validate()` 或 `layout_overlap_report(...)`，必须通过边界、重叠、文本容量、连接线穿框检查。检查失败时继续让组件换布局，而不是把问题留到交付后。
5. 原生绘制：通过 `shape_cookbook.py` 或业务脚本把计划转成 PPT 形状、表格、图表和 SVG 图标；文本嵌入对应对象。
6. 渲染复核：导出 PNG/PDF 后看缩略图和改动页。机器检查不能替代目检。

成熟图形库分层：

- `deck_profile.py`：设计系统锁。抽取并复用字体、颜色、字号和安全框。
- `deck_program.py`：程序化 slide plan 层。把标题、卡片、表格、结论卡和安全区表达成数据结构，再编译为可编辑 PPT 对象。
- `smart_layout.py`：布局求解层。负责网格、堆叠、容量、边界、碰撞和连接线端点。
- `shape_cookbook.py`：绘制层。把布局计划画成可编辑 PPT 对象，并暴露 `diagram_catalog()` / `suggest_diagram()` 供选型。
- `render_qa.py`：渲染检查层。用导出的 PNG 估算焦点、平衡、密度、留白和对比。

本地可用的外部排版系统用法：

- HTML/CSS：适合先验证复杂卡片流、瀑布排布、网格密度、响应式换行。本地能跑浏览器时可截图做参考，但最终应重建为 PPT 原生对象，除非用户接受不可编辑图片。
- LaTeX/TikZ：适合严谨关系图、公式、树、贝叶斯网络、流程块的几何排布。本机可用时借用它的节点坐标和连线逻辑，再转成 PPT 原生形状。学术场景尤其适合公式与定理排版。
- Graphviz/Mermaid：适合快速得到树、DAG、状态机和依赖图初稿。本机可用时用于布局求解；不要直接贴图作为最终交付，要把节点、边和层级关系复刻为可编辑对象。
- OOXML：适合 `python-pptx` 不支持的细节，如文本框 bodyPr、表格 XML、主题色、复杂组合、精确裁切、图表标签和占位符属性。优先封装成 helper 函数，不在业务脚本里散写 XML。

形状组合规则：

- 每个复杂图形先定义一个外层区域，里面再分子区域；所有子对象不得越过外层区域。
- 同一组对象应共享一个布局规则：网格、堆叠、径向、泳道、树、时间轴或力导向，不混用多个互相冲突的规则。
- 连接线只连到形状边界。线段不得穿过含文字的形状；需要跨越时改折线、增加中继点或调整层级。
- 标签、数值和说明必须嵌入形状、表格或图表标签；不要用浮空文本框补字。
- 内容超过容量时，优先分组、分页、折叠为摘要节点或改成表格/图表，不压缩到 14pt 以下。

## 6. 字号与可编辑性

- 默认正文、表格、图表标签与形状内文字均按 14pt 以上处理。
- 新建文字用 `pptx_helpers.L()` / `set_lines()` 或 `shape_cookbook.py`，这些工具会把显式字号钳到 14pt。
- 保存前运行：

```python
changed = pptx_helpers.enforce_min_font_size(prs, 14)
remaining = pptx_helpers.small_text_report(prs, 14)
```

- `remaining` 仍有结果时，逐条处理：正文与必要说明提升至 14pt；装饰性微字直接删除；克隆来的密集架构图若必须保留小字，应在交付说明中注明页码和原因。
- 表格如果 14pt 放不下，优先减少列数、拆分页面、横向展开或改成图表；不把单元格文字缩到 10-12pt。

## 7. Python 工具速查

导入：

```python
import sys, os
# skill 目录即本 SKILL.md 所在目录；跨平台用 expanduser 定位 ~/.claude/skills
sys.path.insert(0, os.path.expanduser(r'~/.claude/skills/slideweaver/assets'))
import pptx_helpers as ph
import smart_layout as sl
import deck_profile as dp
import render_qa
import icon_assets
import image_assets
import deck_program as dpgr
```

检查与文本：

- `dump_structure(prs)`：列页面结构、文字、字号谱和内联批注。
- `replace_in_runs(prs, {old: new})`：跨普通形状和表格替换子串，保留原 run 格式。
- `set_lines(shape, [L(...)])`：重建文本框为原生段落、项目符号和标签行；能替换 run 时不要重建。
- `set_text_body_props(shape, margin_pt=4, anchor='mid', no_autofit=True)`：用 OOXML 设置文本框内边距、垂直锚点和禁止自动缩字。
- `est_capacity(shape)`：改长文本前估算容量。明显装不下先精炼或换版式。
- `layout_overlap_report(slide, shapes=None)`：报告文本形状之间可能的遮挡；生成复杂图形后必须运行。
- `grep_text(prs, '关键词|示例词')`：查模板残留或占位文字。

设计系统：

- `dp.build_deck_profile(prs)`：从现有 deck 抽取字体、字号、颜色、安全框和角色色。
- `dp.save_profile(profile, path)` / `dp.load_profile(path)`：缓存 profile。
- `dp.assert_profile_lock(prs, profile)`：列出 profile 外颜色、字体和低于 14pt 的显式文字。

渲染与损坏验证 QA：

- `render_qa.qa_png(path)`：单页 PNG 的 focus/balance/density/whitespace/contrast 粗评分。
- `render_qa.qa_deck(paths)`：批量评分，用于找需要重做的弱页。
- `render_qa.write_report(rows, path)`：写出 CSV 检查表。
- `verify_opens_com(pptx)`：读写模式打开验证 pptx 不损坏，返回 `(ok, msg)`；交付前必须调用，`ok=False` 即文件被 PowerPoint 拒绝（0x80070570），必须重生成。
- `verify_charts_com(pptx)`：比对 PowerPoint 识别的图表数与文件 chart part 数，返回 `(ok, msg)`；含图表的 deck 交付前必查，`ok=False` 说明图表被“修复”删除。

布局计划：

- `dpgr.SlidePlan(...)` / `dpgr.Block(...)`：用数据结构描述页面，而不是直接手写坐标。
- `dpgr.draw_slide_plan(slide, plan)`：把 slide plan 编译为标题、卡片、表格和结论卡等原生 PPT 对象。
- `dpgr.card_grid_plan(...)`：自动把条目排成可读卡片网格，放不下时返回摘要节点。
- `sl.Box(name, x, y, w, h, text=...)`：定义区域或节点。
- `sl.LayoutPlan(canvas=...)`：收集节点和连线，调用 `require_valid()` 做边界、重叠、容量和连线检查。
- `sl.adaptive_grid_boxes(...)` / `sl.adaptive_stack_boxes(...)`：自动选择网格或堆叠；放不下时生成“其余 N 项”摘要节点。
- `sl.grid_boxes(...)` / `sl.stack_boxes(...)`：严格布局工具，只在明确知道内容能放下时使用。
- `sl.edge_points(source, target)`：计算连接线边界端点，避免从中心穿过文字。
- `sl.plan_card_grid(...)`：生成信息卡片计划；底层应优先使用 adaptive 系列。

图形库选型：

- `shape_cookbook.diagram_catalog()`：返回 process / hierarchy / relationship / comparison 四类图形目录。
- `shape_cookbook.suggest_diagram(kind, count=...)`：按结构类型和节点数量给出默认函数名；不确定时先查它，不要随手选圆角卡片。

图标与图片：

- `icon_assets.library_summary()`：查看自带图标库各库 SVG 数量。
- `icon_assets.search_local_icons('database', limit=12)`：查自带 SVG 库（bootstrap-icons / heroicons / tabler / simple-icons 等）。
- `icon_assets.copy_icon(hit, out_svg, color='1D78FA')`：复制并重染图标，再用 `add_svg_com()` 插入 PPT。
- `image_assets.search_images('lab', extra_dirs=[...])`：查本地图片和用户素材。
- `image_assets.contact_sheet(hits, out_png)`：生成候选图片联系表，先看图再放进 PPT。
- `image_assets.cache_image_asset(src_or_url, out_dir)`：把选中的本地图片或外部图片缓存到当前工作目录。
- `image_assets.write_source_manifest([...], path)`：记录外部图片或用户图片的来源、许可、作者和使用说明。

对象与图表：

- OOXML helper 优先写在 `pptx_helpers.py` 或独立模块里，再由业务脚本调用；不要在页面生成脚本里散落难审的 XML 片段。
- `swap_image(slide, 图片名, png)`：保留位置尺寸替换图片 bytes。
- `recolor(shape, {'*': '538135'})`：重染硬编码 `srgbClr` 素材。
- `remove_slide(prs, i)`：正确删除页和关系，避免保存时报 Duplicate name。

COM：

- `render_pdf(pptx)`：整稿渲染 PDF。
- `export_png(pptx, out_dir, [页码])`：快速导出指定页 PNG；带视频页用 `render_pdf` 核对。
- `clone_slides_com(src, target, [页码])`：整页克隆到目标 PPT 末尾。
- `clone_shape_com(src, slide_num, shape, target, target_num)`：拆单个组件。
- `search_icons()`、`fetch_icon()`、`add_svg_com()`：Iconify 补缺、下载和插入 SVG；最终 SVG 要保存在本地。

## 8. 素材与图标库（无第三方模板）

本 skill **不附带任何第三方 PPT 模板**。所有版式靠 `shape_cookbook.py` 的函数和 `smart_layout.py` 的布局求解生成，保证可复现、无版权风险。

图标库（自带开源 SVG，git submodule）：

`assets/icons/` 下挂载了开源图标库作为 git submodule，首次使用前在 skill 根目录执行一次：

```powershell
git submodule update --init --recursive
```

自带库（均为开源协议，MIT/类似）：

- `bootstrap-icons`（twbs/icons）：~2000 线性图标，通用首选。
- `heroicons`（tailwindlabs/heroicons）：少而精的现代线性集。
- `tabler`（tabler/tabler-icons）：最全的线性集之一。
- `simple-icons`（simple-icons/simple-icons）：品牌/机构 logo。

`icon_assets.search_local_icons(query)` 会自动按 `assets/icons/<库>/` 的一级子目录归类发现，无需配置路径。同页尽量只用一个图标集，避免线宽和端点风格混杂。自带库没有合适图标时，再用 `search_icons()` / `fetch_icon()` 走 Iconify 补缺，下载后的 SVG 保存到本地输出目录。

图标使用顺序：

1. 自带 SVG 图标库：`icon_assets.library_summary()` 看库存，`search_local_icons()` 选图。
2. Iconify 补缺：自带没有合适图标时再用。下载后的 SVG 保存到本地输出目录。
3. 不要用 emoji 或截图替代矢量图标。

图片使用顺序：

1. 用户提供图片、现有 PPT 图片、项目截图、实验照片、示意图优先。这些最能提高可信度。
2. 本地没有合适图片时，才搜索公开可用图片。优先选择 Unsplash、Pexels、Wikimedia Commons、官方新闻稿/产品页、政府/高校/机构公开图库。选中的图片要保存到本地工作目录，并记录来源 URL、许可和作者；人物、商标、产品 UI、客户 logo 要额外确认来源。
3. 图片应服务于信息：场景、设备、产品、人物、地点、实验状态、界面截图。不要用抽象氛围图填空。

图片配比建议：`create` 或 `restructure` 模式下，如果超过 8 页，至少安排 1-2 页图文混排或图片主视觉页；如果连续 3 页都是形状/文字，必须主动考虑插入图片或截图来打破节奏。

## 9. 形状素材库

`assets/shape_cookbook.py` 用 python-pptx 生成可编辑示意图，默认 16:9、正文不小于 14pt；传 `palette=ck.GREEN` 可整体切换配色。预览图是 `assets/shape_cookbook_preview.png`，用 `assets/build_shape_cookbook_preview.py` 生成；改 cookbook 后必须重跑脚本，脚本会检查关键节点不重叠，避免预览图缺失或过时。新增复杂图形时，先用 `smart_layout.py` 自动选择布局、合并溢出项、检查碰撞，再纳入 cookbook。

Cookbook 样式约定：使用 `SURFACE`、`SURFACE_ALT`、`STROKE`、`SHADOW` 等材质 token；需要卡片质感时用 `_surface()` 生成轻托底面板；需要强调时用细条或顶部高光，不回退到粗描边和大圆角。

- `chevron_process(slide, items)`：V 形流程箭头。
- `pyramid(slide, levels)` / `funnel(slide, levels)`：金字塔 / 漏斗。
- `cycle(slide, items, center_text=...)`：环形循环。
- `honeycomb(slide, items, cols=...)`：六边形蜂巢。
- `timeline(slide, [(时间, 事件), ...])`：里程碑时间轴。
- `radial(slide, center, items)`：中心放射节点。
- `matrix2x2(slide, quadrants, x_axis=..., y_axis=...)`：2x2 四象限 / SWOT。
- `comparison(slide, left, right)`：左右对比。
- `layered_architecture(slide, layers)`：分层架构图。
- `swimlane_process(slide, lanes, steps)`：泳道流程图。
- `stage_roadmap(slide, stages)`：阶段路线卡。
- `kpi_cards(slide, metrics)`：KPI 指标卡片组。
- `fishbone(slide, problem, bones)`：鱼骨归因图。
- `gantt(slide, tasks)`：甘特排期图。
- `org_tree(slide, root)`：组织树 / WBS 任务分解树。
- `waterfall(slide, items)`：瀑布贡献图。
- `pillars(slide, roof, columns, base=...)`：支柱框架图。

优先级：先用 cookbook 拼装示意图；不将一排普通圆角矩形当作示意图使用。

## 10. 收尾清单

每次交付前逐条写结果，不得只说“检查过了”：

- 文件：是否仅修改了用户当前文件。
- 模式：本次是 `create`、`edit-in-place`、`restructure` 还是 `polish-text`，跳过了哪些不适用步骤。
- 设计系统：是否已抽取或继承 `deck_profile`；`assert_profile_lock` 是否清零或列明例外。
- 结论骨架：新建或重排时，每页标题是否是结论；是否存在“实验结果、项目进展、工作内容”这类主题标题。
- 字号：`enforce_min_font_size` 改了多少处，`small_text_report` 是否清零或列明例外。
- 遮挡：`layout_overlap_report` 或 `smart_layout.LayoutPlan.validate()` 是否通过；若有例外，说明页码和原因。
- 渲染评分：`render_qa` 是否标出红/黄页；红页必须返工，黄页必须目检并说明是误报还是仍需调整。
- 可打开：每个保存的 `.pptx` 是否通过 `verify_opens_com`（读写打开不报 0x80070570）；含图表是否通过 `verify_charts_com`；损坏或残缺的中间文件是否已删除，交付目录是否只留最终 `.pptx`、构建脚本、预览和 QA。
- 文本：逐项确认没有截断、省略号硬塞、占位残留、AI 腔，也没有缺主谓宾或逻辑断裂的句子。
- 数据：每个关键数字是否有来源，正文、图表、图注是否一致；文献引用是否真实可查。
- 可编辑性：截图是否已尽量替换为原生表格、图表、形状或 SVG。
- 构建脚本：复杂新建或重排是否保留本地程序；脚本能否从结构化数据重新生成关键页面。
- 素材闭环：外部图片和 Iconify 图标是否已保存到本地；source manifest 是否写明来源、许可、作者和使用页。
- 版面：是否无重叠、无出界、连接线不压字、无意外留白、对齐平衡且对比度充足。
- 渲染：是否已导出 PDF/PNG 并复查全稿缩略图与改动页。

## 11. 常见问题

- 从旧稿件重新生成，覆盖用户已修改的页面。
- PowerPoint 文件被用户打开，保存报 `PermissionError`；先问，不要强关用户进程。
- 改数字只改正文，图表或图注没有同步。
- 母版中自动继承的 <14pt 文字可能被机器遗漏，扫描后仍需对照渲染图逐页核查。
- 表格列太多却强塞 14pt。应拆分表格、分页或改成图表。
- 摘要化表格后只缩短表格，不重排页面主体。删内容后必须放大主体、补结论卡、改卡片组或拆分页，否则会出现大片无效留白。
- 形状里文字只占一角时，三选一：缩小形状把文字包紧、加大字号让文字填满形状 2/3 以上、或者补点有信息量的内容。
- 复杂图形直接写死坐标。应先让布局器自动选择网格、堆叠、合并或拆页；不要把“布局失败”留给手工补救。
- 只写 PPT 对象，不保留生成程序。复杂页面后续无法复查和迭代，会退回手工修稿。
- 用 HTML、LaTeX、Mermaid、Graphviz 直接导出图片贴进 PPT。这些系统只能当排版参考，最终要重建为原生对象；除非用户明确说接受不可编辑的图片。
- 默认加底部“收束句”或“本页小结”。简单页面不需要总结条；复杂页面需要收拢时，把结论写进标题或自然图注，不加机械标签。
- 图标堆太多。图标只用于识别类别和降低阅读成本，不用于补空白；同页不同图标集混用会显廉价。
- 全稿只有形状和文字。较长 PPT 需要图片、截图或真实素材调节节奏，否则会像自动生成的框图集。
- 长篇 PPT 不分节。8 页以上至少有章节逻辑，12 页以上必须有章节页、进度条或页码体系。
- 外部素材只留 URL、不落本地、不写 manifest。交付后会失去来源线索，也不利于离线复查。
- 圆角矩形卡片 + 左侧竖色条 / 顶部横色条。直角色条画在圆角边上，直角戳出圆弧、视觉溢出，且非 Office 原生版式。强调改用顶部高光细线、内缩色条或纯色；色条贴边时底用直角矩形。
- 交付目录堆满损坏的中间文件。python-pptx 能写出但 PowerPoint 打开报 0x80070570 损坏的 .pptx（反复 save、图表未初始化、进程占用时覆盖都可能触发）；这些 test_/simple/debug/sub 文件必须删除，否则用户会误打开报错，误以为最终交付坏了。每次保存后用 `verify_opens_com` 验证，损坏的须重生成。
