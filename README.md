# Human Academic Figures · Word 原生可编辑学术图表

**Beta 0.3** · [更新报告](RELEASE-v0.3.0-beta.md) · [下载发布包](https://github.com/madsongzi121/human-academic-figures/releases/tag/v0.3.0-beta)　·　[查看技能说明](SKILL.md)　·　[Python 构图配方](references/python_recipes.md)　·　[模型选型指南](references/model_selection.md)　·　[版本记录](CHANGELOG.md)

把论文中的研究步骤、层级、定量指标与映射关系画成 **100% 原生可编辑的 Word 图表**。你可以在 Word 中直接改写节点、移动图框、调整箭头，再导出 PDF 和 300 dpi PNG 用于审阅。

本版提供自动布局、正交布线和基于 PDF 实际字形的排版检查。纯文本模型可根据错误位置和修复提示调整构图。

---

## 四套“图-码同源”黄金示例

| 示例 | 适用场景 | 可运行源码 | 特点说明 |
| :--- | :--- | :--- | :--- |
| **案例一 · 分阶段路线图** | 研究框架总览、多阶段推进与末端应用分流（`M7 + M10`） | [build_stages.py](examples/build_stages.py) | 33 个独立对象，演示 `stage_group` 压线徽章、`ortho_arrow` 跨行 Z 型布线与 1 分 4 共用横梁分叉；成品见 [stages.docx](examples/stages.docx) |
| **案例二 · 纵向数据流** | 方法章节逐步核对数据输入、处理与输出（`M10`） | [build_sequence.py](examples/build_sequence.py) | 25 个独立对象，沿单一纵轴展示步骤流转；成品见 [sequence.docx](examples/sequence.docx) |
| **案例三 · 多层级指标树** | 目标-准则-指标体系或谱系分解（`M9 / P1`） | [build_hierarchy_tree.py](examples/build_hierarchy_tree.py) | 30 个独立对象，演示左侧层名标尺与无箭头直角归属树线（`arrow_tips=False`） |
| **案例四 · 三线表棒棒糖点图** | 多方法 × 多定量指标横向对比（`P4`） | [build_lollipop_table.py](examples/build_lollipop_table.py) | 67 个纯矢量独立对象，零位图、零导引杆穿字、本文方法整行高亮 |

![潮州工夫茶分阶段模型，前两行依次呈现动作采集与重建、交互分析与建库，末端由设计转译分出四项应用](examples/stages.png)

---

## 核心特性（为什么轻量/纯文本模型也能画好）

1. **统一高阶 Python 排版原语（底层仍 100% 展开为独立 OOXML 形状）**：
   - `row_slots` / `col_slots` / `ring_positions` 替代手工毫米算术；
   - `card(..., h=None, auto_wrap=True)` 自动均衡折行与算高，返回 `BoxRef` 端口句柄（`.top / .bottom / .left / .right`）；
   - `stage_group` / `arrow` / `ortho_arrow` / `tree_fork` / `tree_merge` / `lollipop_table` / `auto_caption` 一行完成复杂学术排布与自动图注定位。
2. **防幻觉约束（`declare_plan`）**：
   - 任何闭环/反馈回箭（`is_feedback=True`）必须附带原文 `evidence`，防止模型凭空脑补循环关系。
3. **双重确定性编译门禁（`figure_cli.py`）**：
   - **6 项 OOXML 防变形审计**：零群组、零空文本框、线条不带文本框、锁定 `<a:noAutofit/>`、尺寸一致、禁用底色校验；
   - **8 项 PyMuPDF 真实字形与几何审计**：自动捕获**孤字折行（`ORPHAN_WRAP`）、静默文字裁切（`TEXT_CLIPPED`）、文字溢框、导引杆/连线穿字（`LINE_THROUGH_TEXT`）、穿框、框体重叠、歪斜/悬空箭头、图注撞顶与跨页溢出**，并输出精确到毫米的修复指令与 `10 mm` 标尺碰撞调试图。

---

## 快速开始

```bash
git clone https://github.com/madsongzi121/human-academic-figures.git
cd human-academic-figures
python3 -m venv .venv
source .venv/bin/activate
python3 -m pip install python-docx pymupdf
```

需要 Python 3.9+ 与 LibreOffice（可通过环境变量 `SOFFICE_BIN` 指定 `soffice` 路径）。

### 运行自检与审计命令

```bash
# 1. 运行端到端自检（生成 DOCX、PDF、PNG 并通过双重审计）
python3 scripts/figure_cli.py selftest /tmp/human-academic-figures-check

# 2. 运行任意黄金示例或你自己的 Python 构图脚本
python3 scripts/figure_cli.py run examples/build_stages.py --out-dir /tmp/haf_demo

# 3. 对已有 .docx 执行 OOXML + 300 dpi 导出 + PyMuPDF 字形与几何审计（可选 --debug-grid 输出 10mm 标尺图）
python3 scripts/figure_cli.py audit examples/stages.docx --out-dir /tmp/haf_demo --expected-pages 1
```

---

独立审计的 `--expected-pages` 目前只检查超页。自定义脚本需调用 `finalize_document` 或另行运行 `audit`。

## 如何选择模型图

| 读者想弄清什么 | 建议构图 | 对应示例 / 配方 |
| :--- | :--- | :--- |
| 研究如何分阶段推进 | 分阶段路线、节点数据流（`M7 / M10`） | [build_stages.py](examples/build_stages.py) · [build_sequence.py](examples/build_sequence.py) |
| 目标如何逐层分解 | 多层级指标树（`M9`） | [build_hierarchy_tree.py](examples/build_hierarchy_tree.py) |
| 多方法定量指标如何对比 | 三线表融合纯矢量点图（`P4`） | [build_lollipop_table.py](examples/build_lollipop_table.py) |
| 系统由哪些层次/条件支撑 | 分层架构、多面支撑（`M1 / M3`） | [python_recipes.md](references/python_recipes.md) |
| 哪些因素共同影响核心 | 中心辐射、同心机制（`M2 / M6`） | [python_recipes.md](references/python_recipes.md) |
| 两套体系对比或角色协作 | 中轴对照、映射矩阵、协作泳道（`M4 / M5 / M8`） | [python_recipes.md](references/python_recipes.md) |

更多选型细节见 [模型图选型与构图](references/model_selection.md)、[六种学术图版蓝图](references/layout_patterns.md) 与 [Word 排版避坑清单](references/ooxml_pitfalls.md)。
