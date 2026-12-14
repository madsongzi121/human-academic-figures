---
name: word-native-academic-figures
metadata:
  version: "0.2.0-beta"
description: >-
  Create handcrafted-quality, 100% natively editable academic figures (architecture
  diagrams, conceptual models, indicator hierarchies, role-based workflows, multi-sample visual matrices, pure-vector metric dot
  plots, and comparison panels) directly inside Microsoft Word (.docx) using ungrouped
  OOXML shapes, lines, and crisp sub-images. Includes a built-in《包装工程》preset plus
  general Chinese/English journal presets, a 6-point macOS Word anti-deformation audit,
  and 300-dpi visual verification. Use whenever the user asks to draw or rebuild
  academic paper figures natively in Word so every box, line, label, and image remains
  directly editable.
---

# Word 原生手工质感学术图表制作（word-native-academic-figures）

本技能用于在 Microsoft Word（`.docx`）内直接生成**100% 原生独立可编辑、具备手工排布质感、零变形**的学术论文图表，避免导出的位图死图无法改字、也避免普通代码绘图常见的海报感与排版拥挤。

---

## 第 0 步：启用必问——确认期刊模板预设（强制交互）

**每次启用本技能时，在动手画图或写脚本之前，必须先向用户确认模板选择**（除非用户在本轮指令中已明确指定模板）：

> 默认内置 **《包装工程》学术图版预设**（纯白底、宋体/黑体 + Times New Roman、黑/深灰主骨架、朱砂红 `#B8322A` 与靛蓝 `#243B55` 克制点缀、中英文双语底部图注）。
> 请询问用户：
> 1. **采用默认模板（《包装工程》预设）**（推荐）
> 2. **中文科技/图学核心期刊预设**（纯白底 + 黑/深灰 + 靛蓝单强调色，适合《图学学报》《中国图象图形学报》《丝绸》等）
> 3. **英文 SCI / IEEE / ACM 极简预设**（纯白底 + Arial/Times New Roman + 钢蓝/暗红配色，仅英文图注）
> 4. **自定义模板**（由用户提供参考论文/模板图片、指定字体、配色与尺寸）

待用户确认模板后，再进入以下 5 步标准作业流。

---

## 标准 5 步作业流

### 第 1 步：内容精简与版式选型（同风格、异排版）
- **先识别关系，再精简文字。** 确定图题要回答的问题，保留限定词、步骤依赖、分支去向和用户要求的原文。期刊预设决定字体、用色和图注，图型由材料中的关系决定。
- **模型图、技术路线、理论框架、指标体系、协作流程或参考图迁移**先读 [模型图选型与构图](references/model_selection.md)。按主关系选骨架，必要时只在局部借用另一种构图。没有依据的循环、并行、权重和因果关系不得添加。简单单链可直接绘制。
- **样本谱系、双钻、分步矩阵、定量比较、渲染对照、应用样机**按 [原有六种图版](references/layout_patterns.md) 选型。混合任务先确定读者需要追踪的主关系，再选局部证据版式。
- **排版前**用一句话说明选择理由，已有明确要求时直接执行。**导出后**按目标栏宽核对读序、分支归属、回箭依据和灰度可辨性，必要时展平或拆图后重做审计。
- **严控版面边界**：A4 竖版推荐内容宽度 `180 mm`（左右各留 `15 mm`），所有图形无大号顶部海报横幅，图题统一放在底部图注。

### 第 2 步：子图素材预处理（如含图片）
- **紧裁与同比例**：同行/同组子图必须预先紧裁掉多余黑边/白边，并统一长宽比（如 `4:3`、`16:11` 或正方形），绝不在 Word 里硬拉伸变形。
- **纯白底与清晰轮廓**：若用户要求纯白学术底色，子图背景统一渲染为 `#FFFFFF`，严禁混用 `#F4F3F0` 等米黄灰底；近白色图形加细灰边（`#666666`），需要空间参照的线框/纹理层仅叠加极淡虚线外廓（`stroke="#DCDCDC" fill="none"`）。
- **SVG 拆层要求**：若需按图层拆解 SVG，源 SVG 应直接把 `<path>` 放在各 `<g id="...">` 内，避免 `<defs>/<use>` 导致拆层渲染为空。

### 第 3 步：毫米级原生 Word 画布编程
直接复用 [scripts/word_canvas.py](scripts/word_canvas.py) 中的 `WordPageCanvas` 与 `PRESETS` 编写单页或多页生成脚本：
- `cv.shape(...)`：绘制独立矩形/圆角矩形/椭圆文本框，自动锁定 `<a:noAutofit/>` 与 `snapToGrid=0`；纯外框/无字图形传 `lines=None`（自动省略 `<wps:txbx>`）。
- `cv.line(...)`：绘制直线与箭头连接线（永不生成空文本框，支持 `dash`、`head`、`tail`）。
- `cv.pic(...)`：按精确毫米尺寸插入图片并可选细边框。
- `cv.text_above_image_box(...)`：在同一形状框内实现无重叠的 **“上文下图”** 混排（图片段落强制 `w:lineRule="auto"`）。
- `cv.caption(...)`：按所选模板预设自动输出中英文或纯英文底部图注（中文图序与题名间空 2 格，英文空 1 格）。

### 第 4 步：6 项 OOXML 防变形自动审计（必跑门禁）
生成 `.docx` 后，必须调用 `audit_ooxml(docx_path, ...)` 验证全部页面满足：
1. `wpg_groups == 0`（零群组锁死，所有元素独立可编辑）
2. `empty_txbx == 0`（无空文本框）
3. `line_with_txbx == 0`（线条/箭头绝不带文本框，防止 macOS Word 缩成短线）
4. `missing_noAutofit == 0`（全部形状锁定不自动缩放）
5. `extent_mismatch == 0`（`wp:extent` 与 `a:xfrm/a:ext` 严格一致）
6. 若要求纯白底，额外启用 `banned_hex_by_page` 校验无残留米黄/浅红底色。

详细避坑原理见 [references/ooxml_pitfalls.md](references/ooxml_pitfalls.md)。

### 第 5 步：300 dpi 本地导出与视觉审查精修（必做）
1. 调用 `export_pdf_and_pngs(docx_path, out_dir, dpi=300)` 将 `.docx` 通过 LibreOffice（挂载系统字体）转为 PDF，并把每页导出为 300 dpi PNG **直接保存在用户本地目标文件夹**。
2. 用读图工具逐页肉眼检查渲染后的 PNG，重点排查：
   - 数据点图的导引杆/坐标线是否穿过数值标签（数值统一放圆点右侧并留足余宽）；
   - 卡片标题是否存在“最后一个字孤零零换行”（孤字折行）；
   - 上下视觉配重是否平衡（杜绝头重脚轻）；
   - 表格单元格内嵌缩略图是否被固定行距截扁。
3. 发现任何视觉瑕疵立即微调毫米坐标或字号重跑，直至 100% 干净再交付给用户。
4. **合稿纪律**：在用户审阅批准图版前，单独在图版 `.docx` 中制作预览，**不要擅自覆盖用户的论文主稿**。
