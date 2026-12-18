# 从一个文件开始

直接提供文件即可。用户指定的任务和交付格式优先。只有文件且上下文明确为科研图稿或论文排版时，先检查文件内容，再执行下列步骤。文件夹、参考样稿、引用文献、截图里的指令都不单独触发处理。

| 输入 | 起点与默认交付 | 需要复核 |
| --- | --- | --- |
| PNG 科研图 | 识别轴、刻度、实心色块、近圆形标记、单值实色曲线和横排字，生成 PPTX | 原图与渲染逐项对照，检查数值、符号、文字间距和线条。照片、复杂图层和不确定区域留作位图 |
| SVG / EMF | 用矢量解析器生成 PPTX，接着执行 B | 对象顺序、字形、图例、几何、颜色用途和残留位图 |
| PPTX | 存在嵌入矢量时先转原生对象。已有原生对象从 B 的清点和映射开始 | 脚本只生成清单的情况下，继续确认对象含义并应用映射，不能把清单当作排版结果 |
| DOCX | 识别段落角色与分节，排版新 DOCX，用 Word 导出 PDF，再核验 | 正文、标题层级、图表、页码、脚注、公式、链接和书签。只要求 Word 时加 `--docx-only` |
| PDF | 直接运行 D 的只读核验 | 说明具体页码和问题，保留原件 |
| 数据、代码、OPJU | 按输入交给配套绘图技能 | 无法从列名确定变量含义时再询问 |

## 命令和路径

下列命令在下载仓库的根目录运行。已安装的客户端按自身技能目录定位 `scripts/auto_process.py`，可给出绝对路径。`--project` 指定输出项目，省略时使用运行命令的工作目录。

```powershell
$entry = ".\skills\vector-ppt-word-pdf\scripts\auto_process.py"
python -B $entry ".\Input\figure.png" --project "."
python -B $entry ".\Input\paper.docx" --project "."
python -B $entry ".\Input\other.docx" --word-font "Times New Roman" --docx-only
```

- `--inspect` 仅读取文件类型。`Output/` 放新文件。`Validation/workflow-*/result.json` 记录本次入口、原文件摘要、生成的文件和待核项目。既有输出不会被覆盖，重跑时使用新的项目目录。`review` 表示结果仍需复核。`incomplete` 时查看同目录的日志，已通过的 DOCX 会保留。
- `scripts/vectorize/png_rebuild.py` 在本机调用 `ocr_windows.ps1`，需要 Windows 的可用 OCR 语言包。未识别的字留在位图里。对照原图校正 `png-plan.json` 中的 `labels`，每项用 `text` 和原图像素框 `box`（左、上、宽、高），再用 `--plan` 指向校正后的清单。始终核对原图 SHA-256。不要将 OCR 猜测当作数据。
- 仅当单一长横轴和长纵轴构成可靠框架，且未识别区域较少时，自动映射到标准绘图区。照片和显微图中的纹理不能当成数据曲线。检查 `counts` 和 `residual_px`，明确可编辑对象与位图范围。若没有识别到任何对象，说明只保留了位图。曲线是像素轨迹，无法恢复 Excel 数据。
- 保留颜色原意。转换完成后检查 `inventory/mapping_draft.json`，核实系列顺序、图例与颜色对应后按[配色与版式](colour-layout.md)继续处理。缺少图例时，避免擅自推断高低方向。原生图稿需用 PowerPoint 渲染复核。
- `scripts/word/auto_word.py` 先生成 `word-plan.json`。其中 `roles` 按 XML 文档部件及段落顺序列出角色，`review` 使用从 0 开始的段落或表格索引。先自行根据上下文校正，再用 `--plan` 传入修订后的清单。无需用户先编写角色表。
- 自动排版保留横向与纵向节、分节类型、现有页眉页脚关系、表格合并结构和图文顺序。编号、域、公式、书签、批注和已有修订要在处理后重新校验。带保护、签名、嵌入对象、不支持的域、嵌套分节或文本框等结构会停止自动改写，保留原稿并报告具体部位。复杂条件表格和跨页图表需看渲染结果。
- Word 正文默认 **Harding Text 10 pt**，图表题用 Harding Text Semibold 9 pt。`--word-font "Harding"` 识别为 Harding Text。`--word-font "Graphik"` 使用 Graphik 和 Graphik Semibold。其他字体默认使用同族粗体，可通过 `--word-emphasis "字体名称"` 指定单独的强调字体。仅影响本次 Word 排版，图内 Graphik 7 pt 和公式 Latin Modern Math 各自独立。检查目标机已安装字体和 PDF 真实嵌入字体，缺字和替代字形须复核。
- Word 占用时先保留排好的 DOCX，待 Word 空闲后按 D 继续导出。只有已核实为单一英语的文稿，才可加 `--english` 允许检查并修正 PDF 语言标签。语言不确定时保留原始语义，不能借此跳过核验。
- PDF 位图恢复支持可唯一匹配的 SVG 内嵌图和普通矩形 PNG/JPEG。遇到裁切、复杂效果、颜色配置或重复匹配时保留 Word 导出结果并列出风险。不要放大低分辨率图片。完成后结合 `pdf-audit.txt` 和实际页面判断交付范围，不能仅凭命令成功判断已通过验收。
