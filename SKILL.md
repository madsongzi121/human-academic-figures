---
name: word-native-academic-figures
metadata:
  version: "0.3.0-beta"
description: >-
  Create handcrafted-quality, 100% natively editable academic figures (architecture
  diagrams, conceptual models, indicator hierarchies, role-based workflows, multi-sample
  visual matrices, pure-vector metric dot plots, and comparison panels) directly inside
  Microsoft Word (.docx) using ungrouped OOXML shapes, lines, and crisp sub-images.
  Features a high-level Python layout/auto-routing engine (zero manual coordinate math),
  anti-hallucination plan constraints, a 6-point macOS Word OOXML anti-deformation audit,
  and a deterministic PyMuPDF true-glyph & geometry compiler audit so both text-only
  coding models (e.g. DeepSeek) and multimodal models deliver publication-grade figures.
  Use whenever the user asks to draw or rebuild academic paper figures natively in Word.
---

# Word 原生手工质感学术图表制作（word-native-academic-figures · v0.3）

本技能通过**统一的高阶 Python 布局原语 + 确定性编译器审计闭环**，在 Microsoft Word（`.docx`）内直接生成**100% 原生独立可编辑、零群组、零变形、具备手工排布质感**的学术论文图表。即使在**无读图能力（纯文本代码模型，如 DeepSeek）**下，也能依靠 PyMuPDF 真实字形与几何碰撞审计器稳定产出高质量图版。

---

## 第 0 步：启用必问——确认期刊模板预设（强制交互）

**每次启用本技能时，在写脚本或画图之前，必须先向用户确认模板选择**（除非用户在本轮指令中已明确指定模板）：

> 默认内置 **《包装工程》学术图版预设**（纯白底、宋体/黑体 + Times New Roman、黑/深灰主骨架、朱砂红 `#B8322A` 与靛蓝 `#243B55` 克制点缀、中英文双语底部图注）。
> 请询问用户：
> 1. **采用默认模板（《包装工程》预设）**（推荐：`packaging_engineering`）
> 2. **中文科技/图学核心期刊预设**（纯白底 + 黑/深灰 + 深靛蓝单强调色：`cn_core_minimal`）
> 3. **英文 SCI / IEEE / ACM 极简预设**（纯白底 + Arial/Times New Roman，仅英文图注：`en_sci_clean`）
> 4. **自定义模板**（由用户提供参考论文/模板图片、指定字体、配色与尺寸）

待用户确认模板后，严格按以下 **4 步编译器状态机** 执行。

---

## 第 1 步：关系提炼、IF-ELSE 选型路由与防幻觉门禁

在写任何画布代码前，先用 30 秒完成**结构定型**（不要把论文整段原话塞进框里）：

### 1.1 快速 IF-ELSE 选型路由表（命中后只读对应黄金示例或配方）
| 材料主关系判断（按序匹配） | 选定图型 | 优先参考（按需读取，勿全量通读） |
| :--- | :--- | :--- |
| 多方法 × 多定量指标数值对比 | **P4** 三线表棒棒糖点图 | 直接仿写 [examples/build_lollipop_table.py](examples/build_lollipop_table.py) |
| 纯“总目标 → 准则 → 指标”父子分解（无时间先后） | **M9** 指标树 | 直接仿写 [examples/build_hierarchy_tree.py](examples/build_hierarchy_tree.py) |
| 步骤较多且可归为 2–3 个清晰阶段（或末端多方向分流） | **M7 + M10** 分阶段路线 | 直接仿写 [examples/build_stages.py](examples/build_stages.py) |
| 单一主轴逐步核对每步输入/处理/产物（方法章节） | **M10** 纵向数据流 | 直接仿写 [examples/build_sequence.py](examples/build_sequence.py) |
| 明确包含“角色分工 + 跨阶段交付物” | **M8** 分阶段协作泳道 | 查 [references/python_recipes.md](references/python_recipes.md) `M8` |
| 两组方法/证据围绕同一问题对照或映射 | **M4 / M5** 中轴对照或映射 | 查 [references/python_recipes.md](references/python_recipes.md) `M4/M5` |
| 核心受多层/多面/辐射因素共同支撑或循环作用 | **M1 / M2 / M3 / M6** | 查 [references/python_recipes.md](references/python_recipes.md) `M1–M6` 与 [references/model_selection.md](references/model_selection.md) |
| 含实拍样本库、多样本分步矩阵、渲染对照、样机图 | **P1 / P2 / P3 / P5 / P6** | 查 [references/layout_patterns.md](references/layout_patterns.md) 与 [references/python_recipes.md](references/python_recipes.md) |

### 1.2 三条硬纪律（写代码前自检）
1. **必声明计划**：脚本开头必须调用 `cv.declare_plan(question=..., archetype=..., rationale=..., source_text=...)`，并在回复中用**一句话**向用户说明图型选择理由。
2. **严禁无依据脑补回箭/权重**：只有用户材料明确写出“退回修改/反馈修正对象”时，才允许画回箭，且必须在代码里显式传入 `is_feedback=True, evidence="用户原文短句"`（否则引擎自动拦截报错）。
3. **文字精简预算**：主标题 `≤ 10` 个汉字（含序号），副标每行 `≤ 14` 个汉字且最多 2 行；严禁保留顶部海报大横幅，图题统一放底部图注。

---

## 第 2 步：子图素材预处理（仅当图表含图片/SVG 时执行）

- **紧裁与同比例**：同行/同组子图必须预先紧裁黑/白边并统一长宽比（如 `4:3`、`16:11` 或正方形），绝不在 Word 里硬拉伸变形。
- **纯白底与清晰轮廓**：若要求纯白底（`pure_white=True`），子图背景统一为 `#FFFFFF`，近白图形加细灰边（`#666666`）。
- **SVG 拆层**：源 SVG 应直接把 `<path>` 放在各 `<g id="...">` 内，避免 `<defs>/<use>` 导致拆层渲染为空。

---

## 第 3 步：统一高阶 Python 画布编程（严禁手算坐标与七元元组）

基于 [scripts/word_canvas.py](scripts/word_canvas.py) 编写独立 Python 脚本，**必须优先使用以下高阶原语**（底层自动编译为 100% 无群组、独立可编辑的 `wp:anchor` OOXML 对象）：

1. **列/行网格求解（禁手算均分）**：
   - `cols = cv.row_slots(cols=3, gap=8.0, x=15.0, total_w=180.0)`（或传 `ratios=[36, 28, 36]`）
   - `rows = cv.col_slots(rows=5, row_h=16.0, gap=6.5, y=30.0)`
   - 环形/辐射构图用 `cv.ring_positions(cx, cy, rx, ry, count, box_w, box_h)`。
2. **语义卡片（禁手写 7 元位置元组）**：
   - `b = cv.card(x, y, w, h=None, title="① 标题", subtitles=["说明"], variant="default", auto_wrap=True)`
   - `variant` 取值：`"default"`（普通步骤）、`"primary"`（靛蓝主结构/阶段产物）、`"accent"`（朱砂红关键转折，全图克制使用 1–2 处）、`"ghost"`（顶部无框来源标题）、`"badge"`（层级标尺）、`"muted"`（辅助项）；需要顶栏机制卡传 `header_bar=True`。
   - 返回 `BoxRef` 句柄，直接通过 `b.top / b.bottom / b.left / b.right / b.top_at(dx=...)` 取端口。
3. **阶段分组容器**：
   - `g = cv.stage_group([b1, b2, b3], title="阶段名", style="top_badge")`（自动生成 `behind="1", fill=None` 外框 + 居中压顶边白底标题徽章；也支持 `style="dashed_zone"` 与 `style="left_rail"`）。
4. **正交连线与树形分叉（禁手算折点）**：
   - 直线：`cv.arrow(b1.right, b2.left, style="primary", label="可选动作词")`
   - 折线/绕行：`cv.ortho_arrow(b3.bottom, b4.top, route="Z_V", mid=104.0)`（支持 `Z_V / Z_H / VH / HV / U_RIGHT / U_LEFT / U_TOP / U_BOTTOM`）
   - 一对多分叉：`cv.tree_fork(parent.bottom, [a.top, b.top, c.top], arrow_tips=True)`（纯指标/谱系树必须设 `arrow_tips=False`）
   - 多对一汇合：`cv.tree_merge([a.bottom, b.bottom], out.top)`
5. **专用图版与自动图注**：
   - 定量对比直接用 `cv.lollipop_table(...)`；色卡用 `cv.color_swatch_row(...)`；框内上文下图用 `cv.text_above_image_box(...)`。
   - **强制使用 `cv.auto_caption(zh_line, en_line, gap_mm=7.0)`** 自动按画布最低点定位图注，**禁止手动估算 `cv.caption(space_before_pt, ...)`**。
6. **结尾原子化验收调用**：
   - 脚本末尾必须调用：
     ```python
     finalize_document(doc, out_docx, out_dir=out_dir, dpi=300, expected_pages=1)
     ```

---

## 第 4 步：确定性编译器审计与多轮自愈闭环（不可跳过门禁）

使用统一 CLI 运行脚本（自动注入 `PYTHONPATH`，并串联保存 → 6 项 OOXML 防变形审计 → LibreOffice 导出 PDF 与 300 dpi PNG → PyMuPDF 真实字形与 2D 几何碰撞审计）：

```bash
python3 scripts/figure_cli.py run <your_script.py>
# 或对任意已有 .docx 单独执行全套审计与 300 dpi 导出：
python3 scripts/figure_cli.py audit <out.docx> --out-dir <target_dir> --expected-pages 1
```

### 4.1 强制自愈协议（面向 DeepSeek 等纯文本模型的“确定性眼睛”，最多 3 轮）
只要命令退出码非 `0` 或未输出 `ALL AUDITS PASSED`（`0 error(s)`），**严禁向用户交付**，按报错码优先级逐条修改 Python 脚本并重跑：

1. **页面与图注结构类（最高优）**：
   - `PAGE_OVERFLOW`：内容溢出到第 2 页 → 减小纵向 `y` 起点或行距，使总高 `max_y ≤ 252 mm`。
   - `CAPTION_COLLISION`：图注撞框 → 改用 `cv.auto_caption(...)`。
2. **排版碰撞类**：
   - `BOX_OVERLAP` / `OUT_OF_BOUNDS`：框体重叠或超出版心 → 改用 `cv.row_slots(x=15.0, total_w=180.0)` 与 `cv.stage_group()`。
3. **真实字形与孤字类（PyMuPDF 自动捕获）**：
   - `ORPHAN_WRAP`（孤字折行）：按报错提示的精确毫米数加宽框、开启 `cv.card(..., auto_wrap=True)`，或精简该行 2–3 字。
   - `TEXT_CLIPPED` / `TEXT_OVERFLOW_X` / `TEXT_OVERFLOW_Y`：按报错建议值增大 `w` 或传 `h=None` 让引擎自动算高。
4. **连线与对齐类**：
   - `LINE_THROUGH_TEXT` / `LINE_THROUGH_BOX`：连线或导引杆穿字/穿框 → 改用 `cv.ortho_arrow` 绕行或调整标签位置。
   - `CROOKED_LINE` / `DANGLING_ARROW`：线条微歪或箭头悬空 → 全部改接 `BoxRef` 端口（`.top/.bottom/.left/.right`）。
5. **OOXML 防变形底层报错**：详见 [references/ooxml_pitfalls.md](references/ooxml_pitfalls.md)。

### 4.2 交付与合稿纪律
- **视觉终审**：
  - 若当前模型支持读图工具，在通过编译器 `0 error(s)` 后再查看 300 dpi PNG 核对整体视觉配重；
  - 若当前模型为**纯文本模型（如 DeepSeek）**，确保达到 **`ALL AUDITS PASSED`（`0 error(s), 0 warning(s)`）** 后即可交付 `.docx`、`PDF` 与 `300 dpi PNG` 路径供用户审阅；若用户要求微调局部位置，可加 `--debug-grid` 生成带 `10 mm` 坐标标尺的辅助图精准定位。
- **合稿纪律**：在用户审阅批准图版前，只在独立图版 `.docx` 中制作预览，**绝不擅自覆盖用户的论文主稿**。
