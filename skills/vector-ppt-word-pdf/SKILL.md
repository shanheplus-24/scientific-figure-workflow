---
name: vector-ppt-word-pdf
description: >-
  处理直接提供的科研 PNG、SVG、EMF、PPTX、Word 主稿及 SI 和 PDF。按文件内容选择起点，重建可编辑的 PPT 图稿、统一配色、识别多节 DOCX 并排版、指定 Word 字体或导出和核验 PDF。绘图用 Graphik 7 pt，Word 默认 Harding Text。仅从原始数据出图时使用 nature-figure 或 origin-figure。
---

# 科研图稿与论文排版

只给文件时，先读[自动处理与路径](references/automatic.md)，用 `python -B scripts/auto_process.py "输入文件" --project "项目根目录"` 判断起点。用户已限定用途或格式时按其要求。PNG 从 A 的像素重建开始，SVG/EMF 从 A 开始，原生 PPT 从 B 开始，DOCX 从 C 进入排版和 D 的 PDF 导出，PDF 直接检查。脚本输出 `review` 时继续查看计划、应用已核实的映射并检查渲染，处理完再交付。

Word 使用 Harding Text 和 Harding Text Semibold。用户临时指定字体时传 `--word-font`，强调字体可另传 `--word-emphasis`。绘图文字与公式字体不跟随 Word 更换。处理顺序和可编辑范围见下文。

## 开始前

- 阅读[内置规范](profiles/style.md)与[默认配置](profiles/default.md)。图中文字用 Graphik 7 pt，强调用真实 Semibold，数学用 Latin Modern Math。六色板和 Word 样式随技能提供。运行 `python scripts/profile_check.py` 检查默认值。项目差异另用继承 default 的 JSON，按名称从 `SCIENTIFIC_FIGURE_PROFILES` 指定的目录读取。未设置时在 `skills` 的同级目录 `skill-profiles/scientific-figure-workflow/` 查找。该目录的 `fonts.json` 仅用于绘图字体路径。根据脚本支持的选项显式传入项目配置。用户要求原样复制时保留原样。
- 下列路径相对于本技能。完整流程使用 Windows 桌面版 Office 和 Python，依赖见仓库根目录 `requirements-windows.txt`。脚本参数见 `--help` 或文件开头。
- 分别报告结构检查、Office 实测和目视复核的结果。保存失败证据，未验证的环节单独列出。
- 工作副本、日志、哈希与差异图进 `Validation/`，每次写新的文件名。未授权不覆盖输入、不注册字体、不关闭用户进程。PowerPoint 只开自己的只读副本，只关该副本，不 `Quit()`；Word 占用时停止，COM 工具验证私有实例后才操作和关闭。

## A．转为原生 PPT 对象

1. Python/R 用 `nature-figure`，指定 Origin 时用 `origin-figure` 先画数据图。需要进入本链时另存交接 SVG：根元素物理尺寸 cm/mm、文字不转曲。照片保留位图，不重算科学数据。
2. 独立 SVG 用 `scripts/vectorize/svg_to_pptx.py`，EMF 或已有 PPTX 中受支持的 SVG/EMF 图片用 `scripts/vectorize/emf_to_pptx.py`。Origin 的**静态预览**仅在明确选择 `--ole-preview` 时处理；不是将项目数据转成可编辑数据图表。不要让 Office 取消组合或转换为形状。
3. 独立图默认 18 cm 页、原尺寸靠左。核对文本序列、原生上下标、渐变与离散色格、画序、页宽和所有组锁；按物理尺寸用 PowerPoint 渲染。与来源双向比对（±2 px 邻域，每通道容差 40），记录残余区域并目视核对。不能用低差异面积掩盖漏字或错线。[入口和边界](references/vectorize.md)

## B．应用经确认的配色和几何清单

1. 用 `scripts/recolour/scan_colours.py` 清点对象。按系列、柱、坐标轴、背景和例外核准草稿后，用 `scripts/recolour/apply_mapping.py` 写新 PPTX。只有有索引和已知配色含义的科学 PNG 可自动重配色；照片不按同样办法处理。
2. `scripts/layout/apply_profile.py` 读取**当前输入哈希**和显式面板/角色清单，映射数据坐标，字号、刻度和线宽直接取物理值，不随整图缩放。已改色的文件与原件哈希不同，应针对它另核清单。默认单栏数据框 4.0 × 3.6 cm，二栏按比放大，三栏使用标准框。已有轴范围只报告，不改数值。
3. 核对数据路径、柱端、图例和字号后，仍需检查实际图像的碰撞、裁切和字体。具体映射约束和项目例外见 [配色与版式](references/colour-layout.md)。

## C．导出 SVG、放入 Word 并统一版式

- `scripts/pptx_font_coverage.py` 检查源文字；真缺字可用已嵌入的系统字体补，但公式必须在公式字体中有对应字形。用 `scripts/ppt_symbol_font.py` 换符号字体时核对整段文字，不只计目标字符。
- 矢量页用 `scripts/ppt_export_svg.py deck.pptx svg_dir 1 --ppi 500`。这是选择范围的墨迹尺寸，不是整页尺寸；500 是坐标网格，不是照片像素。带位图的页从界面导出后，以 `scripts/svg_picture_restore.py` 分别核对每个放置的身份和源像素。COM `--text-donor` 仅供移植文字，返回 2；`scripts/svg_transplant_text.py` 不应承接图形变化。检查色标边框、柱子填充与线条接缝，详见[像素取整问题](references/pain-points.md)。用 `scripts/svg_audit.py` 检查实例、字号、变换、双轴 ppi。
- `scripts/word_insert_svgs.py in.docx svg_dir new.docx insert.log --text-width <pt>`：用显式占位符，在私有 seed 文档里取得同一 drawing 的后备图；核实 rId、尺寸后嵌入原 SVG 字节及后备 PNG，不在 Word 中另存整篇。不永久关闭修订。单个后备图用 `scripts/word_svg_fallback.py`。
- `scripts/word/word_unify.py in.docx new.docx --roles roles.json`：按各 story 的显式段落角色统一单节文档。正文、首页、行内公式段、标题、图表题、页码等不混用一套段落设置。格式、换图不新增修订；不自动改写原文。用 `scripts/docx_sanity.py`、`scripts/docx_text_compare.py` 和 `scripts/word/math_glyph_check.py` 分别核对包结构、受保护内容和公式实际字符。[Word 规则与验收](references/word-layout.md)
- `scripts/svg_ppt_export_fix.py in.docx deck.pptx fixed.docx fix.log --map auto`：用源 PPT 校正字号和可唯一归属的轮廓线。`scripts/prep_word_svgs.py fixed.docx prepared.docx prep.log --k 8`：补逐字坐标、局部字号、校正直角矩阵，保持 Word 中原放置尺寸。图内弱匹配、CSS 或缺字不能借容差放行。

## D．Word 出 PDF、照片还原和最终核验

1. `scripts/word_export_pdf.py prepared.docx final.pdf` 从最终视图导出带标签和标题书签的 PDF。Word 有时仍写 `/Lang zh`。**仅已确认单一语言**时，可显式加 `--lang en-US --keep-word-pdf raw.pdf`：保留原版，只增量改 catalog 的 `/Lang`，重开核对所有其他对象。签名、加密、声明矛盾或无法确认时拒绝；这不是语言识别或翻译。
2. 有照片时用 `scripts/upres_pdf_photos.py prepared.docx final.pdf restored.pdf photo.log`。必须在 DOCX 中找到可识别的逐次放置，核对裁切/色彩/alpha 和两个像素轴；高于 1200 ppi 按上限处理，低于 300 ppi 报告而不插值。Word 已把文字、照片和渐变合成单幅图时，不拆图猜测，不发布恢复版。恢复到 DOCX 像素不是恢复到 PPT 源像素的证据。
3. 仅适用时用 `scripts/pdf_space_font_swap.py` 处理只画空格的列表字体，不替换可见文字。核对字符位置和渲染。
4. `scripts/pdf_audit.py final.pdf --profile default --ref before.pdf --report audit.txt` 检查**真实嵌入字体**与可见字形、准确 Unicode、书签与链接目标、附件、标签树、语言、细线和逐次放置 ppi；未覆盖也不算通过。预期变更（如单独改语言）须与允许的精确差异对照，不关闭整项检查。`scripts/pdf_render_diff.py` 查看逐页像素，`scripts/svg_glyph_fit.py` 核查可可靠匹配的字形。按最终版面再看公式、线条、图与链接；结构存在不证明阅读顺序无误。
5. 仅交付用户要求的成品；验证目录留证。项目样例出现过非直角图内文字转曲、图内文字不可搜索、Graphik 资源名与实际字体不符、细描边下限等，均需对本次成品单独检查。[已知问题与测量](references/pain-points.md)

**字体不是每次都重装。** 先实测缺字或未嵌入；如确需转换，`scripts/otf_to_ttf.py` 只向新路径输出，保留许可与嵌入权限位。在用户另行授权且有许可、备份和回滚方案后，才在真实终端用 `install_fonts_hkcu.ps1 -Map ... -Apply -LogDir ...`。默认仅预检，`-SelfTest` 不修改系统；模拟通过不代表 Word 对该字体的渲染已经修复。
