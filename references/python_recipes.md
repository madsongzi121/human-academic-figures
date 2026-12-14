# 高阶 Python 构图配方速查（DeepSeek 统一 Python 范式）

所有配方均基于 [word_canvas.py](../scripts/word_canvas.py) 的高阶原语，**最终均自动展开为 100% 独立、零 `<wpg:wgp>` 群组的 Word 原生对象**。确定构图编号后，仅查阅对应的那一条配方即可，无需通读全文。

---

## 一、核心高阶原语 30 秒速查

```python
doc = create_a4_document()
cv = WordPageCanvas(doc, preset="packaging_engineering", pure_white=False)
cv.declare_plan(question="一句话研究问题", archetype="M7+M10", rationale="选型理由", source_text="可选原文依据")

# 1. 网格划分（永远不要手算均分宽）
cols = cv.row_slots(cols=3, gap=8.0, x=15.0, total_w=180.0)          # 等宽三栏
wings = cv.row_slots(cols=3, gap=6.0, ratios=[36, 28, 36])           # 比例三栏（中轴对照）
rows = cv.col_slots(rows=4, row_h=16.0, gap=6.5, y=30.0)             # 纵向等距行

# 2. 卡片（自动均衡折行 + 自动算安全框高，返回 BoxRef 锚点句柄）
b1 = cv.card(x, y, w, h=None, title="① 主标题", subtitles=["短说明1", "短说明2"], variant="default")
# variant: "default" | "solid" | "primary" | "accent" | "muted" | "dashed" | "ghost" | "badge"
# 顶栏机制卡（P6/机制分版）：cv.card(..., header_bar=True, header_h=6.5)

# 3. 阶段/分区容器（自动 behind="1", fill=None；top_badge 自动居中压顶边）
g1 = cv.stage_group([b1, b2, b3], title="阶段名称", style="top_badge")   # 或 "dashed_zone" / "left_rail"

# 4. 锚点连线（严禁手算中心点坐标）
cv.arrow(b1.right, b2.left, style="primary", label="可选动作词")
cv.ortho_arrow(b3.bottom, b4.top, route="Z_V", mid=104.0, style="primary")  # Z_V / Z_H / VH / HV / U_RIGHT / U_BOTTOM
# 仅当用户原文有明确退回/修正依据时才允许画回箭：
cv.ortho_arrow(b4.right, b2.right, route="U_RIGHT", offset=12.0, style="accent_dashed",
               label="退回修正", is_feedback=True, evidence="原文中的退回依据短句")
cv.tree_fork(parent.bottom, [c1.top, c2.top, c3.top], direction="down", arrow_tips=True)   # 流程分流
cv.tree_fork(parent.bottom, [c1.top, c2.top, c3.top], direction="down", arrow_tips=False)  # 指标树归属（无箭头）
cv.tree_merge([c1.bottom, c2.bottom], target.top, direction="down")

# 5. 自动图注与原子化编译审计门禁（永远不要手算 caption 的 space_before_pt）
cv.auto_caption("图 1  中文图题", "Fig. 1 English caption", gap_mm=7.0)
finalize_document(doc, out_docx, out_dir=out_dir, dpi=300, expected_pages=1)
```

---

## 二、十种模型构图（M1–M10）代码骨架

### M1 主线与分层展开
- **布局**：`left, right = cv.row_slots(cols=2, gap=10.0, ratios=[32, 68])`
- **做法**：左侧放概念来源主卡 `src`；右侧用 `col_slots` 纵向堆叠 3–4 个支撑层卡片（或 `prst="parallelogram"` 错位层，层间用 `cv.arrow(layer_i.bottom, layer_j.top, label="驱动/支撑")`）；左侧至右侧用无箭头引导线 `cv.ortho_arrow(src.right, target.left, route="Z_H", arrow_end=False)` 表示局部展开（不误画成因果箭头）。

### M2 核心环与分区映射
- **布局**：`left, right = cv.row_slots(cols=2, gap=16.0, ratios=[44, 56])`
- **做法**：左侧中心放核心椭圆 `core = cv.card(cx-16, cy-10, 32, 20, title="核心机制", prst="ellipse", variant="accent")`，周边等角节点用 `cv.ring_positions(cx, cy, rx=30, ry=26, count=4, box_w=24, box_h=11)` 生成并用无箭头辐射线连向核心；右侧纵排对应维度分区，用 `cv.ortho_arrow(ring_node.right, dim.left, route="Z_H", label="映射维度")` 精准落到真正对应的组。

### M3 核心与多面支撑
- **布局**：`left, mid, right = cv.row_slots(cols=3, gap=8.0, ratios=[22, 56, 22])`
- **做法**：中栏纵向三层（顶部支撑面 → 中央 `variant="accent"` 核心 → 底部基础面）；左右两栏放贯穿全高的竖条支撑条件（仅当材料确有侧向贯穿约束时保留），用水平双向/单向短箭指向中央核心。

### M4 双侧证据与中轴对照
- **布局**：`left, axis, right = cv.row_slots(cols=3, gap=8.0, ratios=[37, 26, 37])`
- **做法**：中轴放共有问题/比较维度卡片（同高对齐，矩形即可，菱形只留给流程判断）；左右两翼按完全相同的 `y` 与 `h` 摆放对应两组方法或证据图（含图时用 `cv.text_above_image_box`），左右指向中轴 `cv.arrow(l_i.right, a_i.left)` 与 `cv.arrow(r_i.left, a_i.right)`。

### M5 双体系与交叉维度
- **一对一**：顶部体系 A 一行 `row_slots`，底部体系 B 同列宽一行 `row_slots`，中间放置“关系/转译机制”带或垂直连接箭 `cv.arrow(a_i.bottom, b_i.top, bidirectional=True)`；左右两侧仅放有依据的分析维度标签。
- **多对多**：改用行列矩阵网格（行头为体系 A，列头为体系 B，单元格用 `cv.card(..., variant="muted")` 写对应关系），避免上下对齐造成一对一误读。

### M6 同心机制与外部作用
- **做法**：中心用 `prst="ellipse"` 放目标核心，周围用 `cv.ring_positions(cx=105, cy=105, rx=46, ry=34, count=N, box_w=38, box_h=14)` 布置等权机制卡（文字保持水平正向，绝不旋转文字）。若无原文明确退回修正依据，使用无箭头连接线或单向汇聚箭；有依据时才用 `is_feedback=True, evidence="..."` 闭环。

### M7 总览链与模块详解（黄金示例见 [build_stages.py](../examples/build_stages.py)）
- **做法**：分阶段容器直接用 `cv.stage_group([s1, s2, s3], title="阶段名", style="top_badge")`；若上部是简短总览链、下部是列对齐详解模块，令上下两行**共用同一份 `cols = cv.row_slots(...)`**，底部共用产物用 `cv.tree_merge([m1.bottom, m2.bottom, m3.bottom], out.top)` 汇合。

### M8 分阶段协作图（泳道）
- **布局**：左列 `rail_w=24mm` 放角色名，右侧 `152mm` 按阶段数用 `row_slots` 分列；
- **做法**：顶部一行放阶段标题 `variant="badge"`；每个角色行用 `cv.stage_group(row_cards, title=role_name, style="left_rail")` 或 `style="dashed_zone"` 框定职责带；跨阶段交接箭头必须加 `label="交付物名称"`。材料仅有步骤无人名时退回 M7/M10。

### M9 目标与指标树（黄金示例见 [build_hierarchy_tree.py](../examples/build_hierarchy_tree.py)）
- **做法**：左侧用 `variant="badge"` 放层名（目标层 / 准则层 / 指标层），右侧逐层用 `row_slots` 同级同高排布，父子间**强制 `cv.tree_fork(..., arrow_tips=False)`**（纯归属无先后箭头）。

### M10 节点与数据流（黄金示例见 [build_sequence.py](../examples/build_sequence.py)）
- **做法**：单链纵向用 `col_slots` + `cv.arrow(prev.bottom, cur.top)`；平行支路先用 `row_slots` 分列，末端一对多分流用 `cv.tree_fork(..., arrow_tips=True)`，多路汇合用 `cv.tree_merge(...)` 并在汇合节点写明融合操作。

---

## 三、六种学术图版（P1–P6）代码骨架

| 编号 | 图版原型 | 推荐调用原语 |
| :--- | :--- | :--- |
| **P1** | 样本分类 + 色卡 + 树状谱系 | 上部 `row_slots` + `cv.pic()`（紧裁等比）→ 中部 `cv.color_swatch_row()` → 下部 `cv.tree_fork(..., arrow_tips=False)` |
| **P2** | 极简双钻闭环 + 框内“上文下图” | 浅灰虚线 `prst="diamond"`（`behind="1", fill=None, dash="dash"`）+ 锚点 `cv.text_above_image_box()` + 实/虚红箭（回箭须附 `evidence`） |
| **P3** | 纯白底多样本紧凑分步矩阵 | `WordPageCanvas(doc, pure_white=True)` + 两级对齐表头 + `N × K` 等比 `cv.pic()` + 中间 K 步用 `cv.stage_group(..., style="dashed_zone")` 围出 |
| **P4** | 三线表融合纯矢量棒棒糖点图 | 直接调用 `cv.lollipop_table(...)`（黄金示例见 [build_lollipop_table.py](../examples/build_lollipop_table.py)） |
| **P5** | 左侧竖向色标栏 + 渲染/线框比对 | 左侧 `8.5mm` 竖向色标条 + 右侧同位上下双行 `cv.pic()`（上渲染图、下纯白底矢量线框） |
| **P6** | 上栏机制分版卡 + 下栏 2×2 样机 | 上栏 `row_slots(3)` + `cv.card(..., header_bar=True)` + 左图右文 → 中央短红箭 → 下栏 `2×2` 等比 `cv.pic()` |
