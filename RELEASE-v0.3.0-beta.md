# Human Academic Figures · Beta 0.3 更新报告

从 Beta 0.2 升级后，可以直接运行四套构图脚本，也可以单独检查已有 Word 图版。新增的 PDF 检查会读取实际渲染出的文字位置，帮助定位仅检查 Word 文件结构时容易漏掉的排版问题。

## 主要变化

| 场景 | Beta 0.2 | Beta 0.3 |
| --- | --- | --- |
| 排布节点 | 手动指定位置与尺寸 | 按行、列、环形分配位置，卡片可自动折行和计算高度 |
| 连接节点 | 按坐标逐段画线 | 可从图框端口生成正交线、树形分叉和汇合线 |
| 确认反馈关系 | 选型指南提示核对依据 | 显式标记反馈时要求填写依据，内容真实性仍需作者判断 |
| 检查版面 | OOXML 结构检查与人工看图 | 增加字形、线条和图框位置检查，可生成带 10 mm 标尺的定位图 |
| 复用案例 | 两份可编辑 Word 样例 | 增加四份 Python 构图脚本及配方指南 |

## 运行验证

本次在 macOS 上通过 LibreOffice 导出并用 PyMuPDF 检查。以下五项均生成 DOCX、PDF 和 PNG，结构检查通过，几何与字形检查均为 0 错误、0 警告。

| 测试 | 独立对象数 | 主要覆盖内容 |
| --- | ---: | --- |
| 引擎自检 | 7 | 基本图框、连线与图注 |
| 工夫茶分阶段路线图 | 33 | 跨行连接与末端四分支 |
| 工夫茶纵向流程图 | 25 | 单轴流程与应用分流 |
| 多层级指标树 | 30 | 层名与无箭头归属线 |
| 三线表棒棒糖点图 | 67 | 纯矢量数值标记与导引杆 |

另用上一版 stages.docx 执行独立审计，成功生成标尺调试图。上述结果仅覆盖这些样例，尚未进行不同模型的出图质量对比或 Windows 版 Word 验证。

## 升级与使用

下载发布附件并解压为独立目录。已有自定义脚本的用户可先保留旧目录，用新版本运行下列命令核对结果。依赖包括 python-docx、PyMuPDF 和 LibreOffice。

```bash
python3 scripts/figure_cli.py selftest /tmp/haf-check
python3 scripts/figure_cli.py run examples/build_hierarchy_tree.py --out-dir /tmp/haf-tree
python3 scripts/figure_cli.py audit examples/stages.docx --expected-pages 1 --debug-grid --out-dir /tmp/haf-audit
```

## 已知限制

- 页数检查只报告超页。实测单页 sequence.docx 指定 --expected-pages 2 仍返回成功，需另行核对缺页。
- run 负责执行脚本。自定义脚本需调用 finalize_document 完成一体化检查，或对输出文件单独执行 audit。
- 版面检查无法判断研究关系和示例数值是否真实，提交前仍需核对原始材料。

[查看 Beta 0.2 至 Beta 0.3 的代码差异](https://github.com/madsongzi121/human-academic-figures/compare/v0.2.0-beta...v0.3.0-beta)
