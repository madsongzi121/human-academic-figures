# Human Academic Figures · Word 原生可编辑学术图表

**Beta 0.2**　·　[下载预发布版](https://github.com/madsongzi121/human-academic-figures/releases/tag/v0.2.0-beta)　·　[查看选型指南](references/model_selection.md)　·　[版本记录](CHANGELOG.md)

把论文中的研究步骤、层级与映射关系画成 Word 图表。你可以在 Word 中直接改写节点、移动图框、调整箭头，再导出 PDF 和 300 dpi PNG 用于审阅。

## 案例一 · 怎样把七个步骤讲成三个阶段？

潮州工夫茶的数字化研究从手机拍摄开始，最后形成四个设计应用方向。面向论文的研究框架图，先让读者看到三个阶段，再读每个阶段内的操作。

![潮州工夫茶分阶段模型，前两行依次呈现动作采集与重建、交互分析与建库，末端由设计转译分出四项应用](examples/stages.png)

**读图线索**　沿第一行读至③，再顺折线进入第二行④。靛蓝边框标出每组产物，朱砂红箭头把⑥数据库接到⑦设计转译。四个应用处于同一级，彼此没有先后顺序。

[下载分阶段模型 Word 源文件](examples/stages.docx) · 33 个独立对象

## 案例二 · 怎样逐步核对数据处理顺序？

同一份材料用于方法章节时，读者更关心每一步接收什么、生成什么。纵向单链让读者沿一条轴线追踪从二维坐标到三维轨迹，再到动作语义的变化。

<p align="center">
  <img src="examples/sequence.png" width="560" alt="纵向七步流程，依次采集、识别、重建、交互分析、结构化、建库及设计转译">
</p>

[下载纵向流程 Word 源文件](examples/sequence.docx) · 25 个独立对象

两个示例都使用《包装工程》风格预设。打开任一 DOCX，试着改写第⑤步的说明。若移动图框，请同时检查独立箭头的端点。

## 如何选择模型图

| 读者想弄清什么 | 建议构图 | 绘制前先确认 |
| --- | --- | --- |
| 研究如何推进 | 阶段路线、节点数据流 | 分支是否汇合，产物交给谁 |
| 系统由哪些部分支撑 | 分层架构、多面支撑 | 上下层之间有什么作用 |
| 哪些因素共同影响核心 | 中心辐射、同心机制 | 有反馈依据时才画回箭 |
| 两套体系有哪些联系 | 双体系映射、交叉矩阵 | 对应关系是一对一还是多对多 |
| 如何比较两组材料 | 中轴对照、同位矩阵 | 双方是否共用比较维度 |
| 谁负责哪个阶段 | 分阶段协作图 | 角色分工与交接内容 |
| 目标如何分解 | 指标树 | 父子归属与指标权重分别取证 |

[10 种模型构图](references/model_selection.md)提供选型条件与误读检查。[6 种图版](references/layout_patterns.md)覆盖样本谱系、双钻、分步矩阵、定量点图、渲染对照和应用样机。复杂构图由 Agent 依据材料编排，仓库提供通用绘图引擎和两个可直接编辑的示例。

## 开始使用

下载并解压发布包，或使用有仓库访问权限的 GitHub 账号克隆。将含有 [SKILL.md](SKILL.md) 的目录交给支持本地 Skill 的 Agent。技能调用名为 `word-native-academic-figures`。

```bash
gh repo clone madsongzi121/human-academic-figures
cd human-academic-figures
python3 -m venv .venv
source .venv/bin/activate
python3 -m pip install python-docx pymupdf
```

使用 Python 3.10 或更高版本。导出预览还需要 LibreOffice，可通过环境变量 `SOFFICE_BIN` 指定 soffice 可执行文件。当前导出配置面向 macOS，中文示例使用黑体、宋体和 Times New Roman。其他系统需核对字体目录和替代字体。

**示例提示词**

> 使用当前目录的 SKILL.md，采用《包装工程》预设。将下列步骤画成 Word 原生可编辑的研究路线图。按采集与重建、交互分析与建库、设计转译分区。保留七个步骤及末端四个并列用途，附中英文图注。导出 DOCX、PDF 与 300 dpi PNG。随后粘贴研究步骤和说明。

也可选择中文科技期刊、英文极简或自定义样式。具体字号与图宽以目标期刊要求为准。

## 检查输出

运行引擎自检，生成一张小型测试图及 200 dpi 快速预览。

```bash
python3 scripts/word_canvas.py --self-test /tmp/human-academic-figures-check
```

[绘图引擎](scripts/word_canvas.py)检查群组、空文本框、线条附带文本框、自动缩放、尺寸一致性，并支持指定禁用底色。最后在目标栏宽核对文字、箭头和分支归属。详见 [Word 排版注意事项](references/ooxml_pitfalls.md)。

## 版本管理

当前预发布标签为 `v0.2.0-beta`。开发更新进入 `main`，每次发布使用独立标签，并同步更新技能元数据和版本记录。复现本版请使用上方发布包。
