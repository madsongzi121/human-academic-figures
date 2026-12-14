# 版本记录

## Beta 0.3 · v0.3.0-beta

[查看更新报告、测试结果与已知限制](RELEASE-v0.3.0-beta.md)

面向 DeepSeek 等轻量/纯文本代码模型全面升级，建立“统一高阶 Python 布局原语 + 确定性排版编译审计”闭环：

- **高阶语义排版与自动布线引擎（`scripts/word_canvas.py`）**：
  - 新增 `BoxRef` 锚点端口、`TextSpec`/`cv.t()` 语义文本角色、`row_slots`/`col_slots`/`ring_positions` 网格求解器；
  - 新增 `card`（均衡防孤字折行与自动框高）、`stage_group`（顶边压线徽章/虚线区/左侧栏）、`arrow`、`ortho_arrow`（`Z_V/Z_H/VH/HV/U_*` 正交布线）、`tree_fork`、`tree_merge`、`lollipop_table`（P4 纯矢量棒棒糖三线表）与 `color_swatch_row`；
  - 新增 `auto_caption()` 并锁定宿主段落 `1 pt` 行高，彻底修复浮动图形导致的图注撞顶问题；自动注入 `<w:doNotAutoCompressPictures/>`；
  - 新增 `FigurePlan` / `cv.declare_plan()` 与回箭原文依据校验（`is_feedback=True` 必须传 `evidence`），在代码层阻断无依据闭环幻觉。
- **PyMuPDF 真实字形与 2D 几何确定性审计器（`scripts/visual_audit.py`）**：
  - 无需视觉读图即可精准捕获孤字折行（`ORPHAN_WRAP`）、静默文字裁切（`TEXT_CLIPPED`）、文字溢框、导引杆/连线穿字（`LINE_THROUGH_TEXT`）、穿框、框体重叠、歪斜/悬空箭头、图注撞顶与跨页溢出，输出毫米级修复建议；
  - 支持用纯 PyMuPDF 生成叠加 `10 mm` 坐标标尺与红框编号的调试图（`*_debug_grid.png`）。
- **原子化构建与审计 CLI（`scripts/figure_cli.py`）**：
  - 提供 `run`、`audit`、`selftest` 一键命令，内置示例通过 finalize_document 串联结构检查、导出和字形几何审计。
- **图-码同源黄金示例库与文档重构**：
  - 补齐 `examples/build_stages.py`、`build_sequence.py`、`build_hierarchy_tree.py`、`build_lollipop_table.py` 四套可运行黄金脚本；
  - 新增 `references/python_recipes.md` 高阶配方速查，重构 `SKILL.md` 为按需路由 + 编译器自愈状态机。

## Beta 0.2 · v0.2.0-beta

首次带版本标签的预发布。

- 收录 10 种模型构图的选型条件与 6 种学术图版布局。
- 提供 Word 原生绘图、OOXML 审计及 PDF、PNG 导出。
- 新增潮州工夫茶分阶段模型和纵向流程的图文对照及可编辑 DOCX。
- 已核验两个案例的结构与导出版面。复杂环形与立体构图目前提供设计指南，跨平台字体适配仍需验证。
