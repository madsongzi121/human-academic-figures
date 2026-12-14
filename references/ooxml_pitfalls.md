# macOS Microsoft Word / LibreOffice OOXML 防变形避坑清单

以下 7 条均为实测中在 macOS Microsoft Word 与 LibreOffice 渲染阶段真实踩过的坑，制作任何原生 Word 图表时必须严格遵守：

1. **严禁使用 `<wpg:wgp>` 群组嵌套**
   - 群组在 Word 中编辑极不方便，且跨平台缩放时内部子形状易整体错位。所有元素均用独立 `wp:anchor` 绝对坐标（`relativeFrom="page"`）定位。

2. **纯线条、箭头、无文字外框严禁包含 `<wps:txbx>`**
   - 若给 `<a:prstGeom prst="line"/>` 或空容器矩形附带空 `<wps:txbx>`，macOS Microsoft Word 打开后会强行将线条缩成 `1 cm` 左右的短线，或将矩形压扁变形。`WordPageCanvas.shape(..., lines=None)` 与 `line()` 已自动省略 `<wps:txbx>`。

3. **每个 `<wps:bodyPr>` 必须显式包含 `<a:noAutofit/>` 且段落设 `snapToGrid="0"`**
   - 否则 Word 会按网格自动撑大行距或缩小字号，导致文字换行错位或溢出卡片底边。

4. **背景分组外框必须 `fill=None (<a:noFill/>)` + `behindDoc="1"`**
   - 即使 `relativeHeight` 设得较小，带白色实体填充的外部大框在某些 Word/LibreOffice 版本中仍可能遮住内部浮动图片或箭头。外框务必设为无填充并置于底层。

5. **`<wp:extent>` 必须与 `<wps:spPr><a:xfrm><a:ext>` 完全一致**
   - 二者哪怕差 1 EMU，Word 保存或重新排版时都可能触发重算导致图形偏移。

6. **框内“上文下图”与表格内嵌缩略图严禁固定行距（`lineRule="exact"`）**
   - 只要图片所在段落设了固定行距（如 `12.5 pt`），Word 和 LibreOffice 会把 `12 mm` 高的图片横向截断成一条窄缝，或让图片向上压住标题文字！
   - 解法：图片段落必须设 `lineRule="auto"`（python-docx 中设 `p.paragraph_format.line_spacing = None`），或使用 `WordPageCanvas.text_above_image_box()` 拆成独立的底框 + 顶文字 + 底浮动图。

7. **导出 PDF 预览必须挂载系统字体且开启无损图片压缩**
   - macOS 无头调用 LibreOffice 时，若不传 `FONTCONFIG_FILE` 指向 `/Library/Fonts`、`/System/Library/Fonts`、`/System/Library/Fonts/Supplemental`，中文字体可能回退为缺字或等宽丑字；
   - Word 文档内建议添加 `<w:doNotAutoCompressPictures/>`，避免 Word 保存时把 300 dpi 子图压缩发糊。
