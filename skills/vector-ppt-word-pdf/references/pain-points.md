# PPT → SVG → Word → PDF：已实测的缺陷

以下记录来自特定 Office 环境，数值用于复测。带效果的图和像素取整两节描述人工排查方法，仓库未提供自动修复这些问题的专用程序。

## 目录

1. 字体
2. PowerPoint 导出 SVG
3. Word 存储 SVG
4. Word 导出 PDF
5. PDF 后处理
6. 环境与进程

## 1. 字体

### Word 不嵌入 CFF 字体
- **现象**：Word 导出 PDF 时，Graphik、Harding Text、Latin Modern Math（都是 CFF `.otf`）一律不嵌入。正文画成轮廓，上面盖一层看不见的 Calibri；SVG 里的文字变成低分辨率位图、字距错乱；Latin Modern Math 默认尺寸的括号丢失。
- **原因**：Word 的 PDF 导出只嵌入 TrueType（glyf）轮廓，与 fsType 无关。改 fsType、重启都没用。
- **处理**：`otf_to_ttf.py` 转成同名 TrueType（cu2qu，误差不超过 1 个字体单位），再用 `install_fonts_hkcu.ps1` 替换注册表里的字体项。
- **检测**：`pdf_audit.py` 显示这些字体为 TrueType，且没有 NOT EMBEDDED。

### 转换后部分斜体字形整体偏移
- **现象**：转成 TrueType 后，部分斜体字形整体偏移。
- **原因**：CFF 不用 hmtx 的 lsb；TrueType 渲染时按 lsb 定位，而原字体里 lsb ≠ xMin。
- **处理**：转换时把 lsb 设为 xMin，步进宽度不变（`otf_to_ttf.py` 已这样做）。
- **检测**：逐字比较转换前后的渲染，或用 `svg_glyph_fit.py` 看残差。

### 主字体缺字时换成后备字体
- **现象**：PDF 里出现 Cambria Math、Times New Roman、Arial、Segoe UI Symbol。
- **原因**：字符不在 run 所用的字体里。PowerPoint 自动换后备字体，SVG 导出时把这个字符单独写成一个 `<text>`；Word 也会这样换。实例：
  -  `∥`、`⊥` 换成了 Cambria Math；
  - docx 公式里普通文本 run（`m:nor`）中的 U+2005、U+200A 空格换成了 Times New Roman。
- **处理**：主字体真正缺字时允许系统字体补字，核验后备字体已嵌入；公式中的缺字不允许。若其他允许字体含该字符而软件意外选了后备字体，可在源头指定含字形的字体：PPT 用 `ppt_symbol_font.py`；docx 修改对应 run 的 `w:rFonts`。
- **检测**：PPT 用 `pptx_font_coverage.py`；SVG 用 `svg_audit.py --allow`；PDF 用 `pdf_audit.py --allow`，会列出页码、文字和码位。

## 2. PowerPoint 导出 SVG

### COM 导出把图片降到 96 dpi
- **现象**：COM `ShapeRange.Export(..., 6)` 导出的 SVG 里，照片都是 96 dpi 的 JPEG 或 PNG。
- **原因**：试过的设置都无效：导出比例、ExportMode 1–4、演示文稿的 `p14:defaultImageDpi` 32767。界面导出也会重新采样，约 500 ppi 的名义密度不保证源照片清晰度或原始像素得以保留。
- **处理**：有照片的页用界面导出后，用 `svg_picture_restore.py` 从 PPT 源图恢复像素并审核匹配结果；只改了文字时，可用 `svg_transplant_text.py` 把 COM 导出里改动的文字行移进已恢复照片的界面导出版。
- **检测**：`svg_audit.py` 报告每张图片的 ppi，接近 96 时应检查导出路径和原图分辨率。

### 字号取整到整数 px
- **现象**：7 pt 写成 9 px（6.75 pt），8 pt 写成 11 px（8.25 pt）；6 pt = 8 px 正好整除，没有误差。上下标（baseline ≠ 0）按 run 字号的 2/3 渲染（实测 7 pt → 4.63–4.74 pt），同样被取整。每个 `<text>` 的起点按真实字号排版，所以字号变小后，"-"、"°"、上下标前会出现小空隙。
- **处理**：`svg_ppt_export_fix.py`。从对应幻灯片（含图表、SmartArt）读出每个 run 的字号（乘 normAutofit 的 fontScale，上下标再乘 2/3），把取整前的精确 px 写回；一个 px 对应多个候选字号时，按与下一个元素的空隙选。字号改了的元素删掉旧的逐字 `x`，由 `prep_word_svgs.py` 按新字号重写。仅剩的约 2 px 的“空隙”是 PowerPoint 省掉的真实空格，只体现在位置上，不用处理。
- **注意**：只修 SVG 不够，Word 还会再取整一次（见 4.“字号按局部单位取整”）。
- **检测**：`svg_audit.py --expect-pt 6,7,8`；修正后 PDF 里图内 span 字号为 6.99–7.01 pt、8.00 pt。

### 轮廓文字
- **现象**：给文字加了轮廓线时，PowerPoint 把文字导出成字形路径，路径上没有 stroke-width，按 SVG 默认的 1 px（0.75 pt）描边，原设计是 0.17 pt；白字细黑边因此看起来像粗黑字。同时还写出一层看不见的 Arial 文字（`fill-opacity="0"`），供检索用。
- **处理**：`svg_ppt_export_fix.py` 找到紧跟着不可见层、且不可见层文字与幻灯片上带 `a:ln` 的 run 相同的描边路径，写回 stroke-width = `a:ln w` / 9525 px。不可见层的字体由 `prep_word_svgs.py` 换成图里的主字体。
- **检测**：`svg_audit.py` 报告 `stroked elements without stroke-width` 和 invisible text；`pdf_audit.py` 的 strokes 部分会出现该页的设计线宽（示例为 0.17 pt）。

### 带效果的图、3D 模型、文字发光仍是 96 dpi
- **现象**：`svg_picture_restore.py` 对带效果（软边、轮廓、旋转后的位图）、3D 模型保留 96 dpi 栅格；文字发光被导出成每个 run 一张 96 dpi 的模糊方块（不是字形形状），边缘 α≈26 被硬截断。同一字符串在一页用两种字号时，按文本作键定字号会判为歧义。
- **处理**：隐藏方法 `Shape.Export(path, 2, w, h, 4)` 输出尺寸不对（要 198 px 得 8 px），不用。改为复制图稿，目标页只留目标形状、背景分别设纯白和纯黑，整页按约 1000 ppi 导出，α = 1 − (W − B)/255、c = B/α 合成后按 `<use>` 位置裁切，降采样与原栅格比对再替换。发光：只给目标 run 保留发光并把文字填成发光色（不透明，SVG 的矢量文字会盖住它）；文字透明时 PowerPoint 不画发光。SVG 里保存的是未旋转、未裁切的原图时（变换和 clip 完成其余），直接写回 PPT 原图字节，用低频比对（1/4 尺度 corr）确认。按对象位置区分同名文字，遇到歧义时人工核对。

### −90° 写成带浮点误差的矩阵
- **现象**：PowerPoint 把 −90° 写成 `matrix(-1.83697e-16 -1 1 -1.83697e-16 …)`（270° 的余弦），+90° 写成 `matrix(6.12323e-17 1 -1 6.12323e-17 …)`。前者会让 Word 把竖排文字转成曲线（见 4.“旋转文字被转成曲线”）。
- **处理**：`prep_word_svgs.py` 把绝对值小于 1e-9 的矩阵分量写成 0。

### 每个对象各自取整到像素网格，相接的对象拉开、填充与轮廓错开
- **现象**：刻度与色标间可能出现约 0.025 cm 白缝，柱子填充与轮廓相差半像素，密集标记可能变成空心弧线。
- **原因**：COM 导出时每个对象各自对齐到 96 dpi 像素网格，而且填充和轮廓分开处理。预设形状：填充的四角取整到整数，轮廓取整到半像素，宽高也随之改变。自由曲线：整体平移，让外框原点落到整数（填充）或半像素（轮廓）；细线或零宽轮廓可偏 0.5–2 px。图片：裁剪框取整，宽高也取整（5.30 → 5.00 px），偶尔放宽 1 px 以上。直线：起点对齐到半像素。文字只把基线取整，影响小。旋转形状不取整（圆心偏差 < 0.06 px）。所以同一形状的填充和轮廓、PPT 里相接的两个对象，相对位置最多错开 1 px（0.026 cm）。黑框若是单独的原生轮廓，它和刻度一起对齐到半像素，彼此仍相接，但与里面的填充或图片之间仍会错开约 0.2 px。
- **处理**：保留 PPT，按下列方法将 SVG 非文字对象放回原来的几何位置。
  1. 从 PPT 算出每个可绘对象的精确外框：组的 chOff/chExt、旋转、翻转都要计入；custGeom 用路径点，预设形状用 xfrm 外框，直线用端点，图片用 xfrm 外框。
  2. 与 SVG 元素配对。PowerPoint 按 spTree 顺序写 SVG，每个对象写一到两个元素（先填充、后轮廓）。配对用单调动态规划，在种类、颜色和外框容差（1.05 px；细线 2.1 px；图片 1.6 px）内找成本最低的顺序对齐。只按“最近外框”贪心配对时，密集的同形标记会错配到相邻对象。
  3. 按轴做“取整框 → 精确框”的缩放加平移。变换写在元素上；元素单独处在裁剪组里时，写在最外层裁剪组上。
  4. 虚线路径被沿线缩放时，把 `stroke-dasharray` 除以该缩放，段长保持 PPT 设定（线宽 × custDash 百分比）。
  5. 文字和旋转形状不动。
  6. 用 `bytes_preserve.py` 按原字节写回，只替换 transform 和 dasharray。

- **检测**：
  - 在 PPT 中先检查线端是否与图片框、渐变框相接。
  - 全面检查用渲染比对：Chrome 渲染 SVG，每 slide px 6 个渲染像素；PowerPoint 渲染页面，宽 8000，按帧变换对齐。对墨迹（min RGB < 215）做 9 px 的横竖闭运算求缝，只保留“SVG 发白、比 PPT 亮 80 以上，且 PPT 在 ±4 px 内没有缝”的整条缝；去掉文字后再渲染一次，作为文字遮罩。
  - 判读残留时注意：PowerPoint 渲染器把线宽取整到整数设备像素（1.33 px × 11.76 → 16），虚线周期随渲染分辨率变化，所以虚线相位、粗线边缘的细缝和 PPT 截图对不上是正常的。以 PPT 文件里的定义为准，不以 PPT 渲染为准。
  - 最后用 Word 导出的 PDF 放大确认。
- **附带**：对整张原图按 1000 ppi 上限缩小并存成 JPEG。图片只用到很窄的一条（色标）时，这样会把细黑框压糊、边缘出现色晕。只截取可见的那一条，用原像素无损写回，x/y/宽/高按原像素窗口写。

## 3. Word 存储 SVG

- Word 插入 SVG 后会重新序列化（宽高、scale、clipPath 都可能变），并生成 PNG 后备图。实测配对必须按同一 drawing/rId 和实际 extent 验证；当前 `word_insert_svgs.py` / `word_svg_fallback.py` 在私有 seed 中取得并核验后备图，再写回原 SVG 字节。不能把 Word 临时重写的 SVG 当作已证明与源图等价。
- 替换单张图时，不要在 Word 里打开整篇文档再另存，否则 Word 可能重算域、改写创建时间等。改用 `word_svg_fallback.py` 在空白文档里生成 Word 存储的 SVG 和 PNG 后备图，再在 zip 层替换这两个部件。
- Word 另存会写入新的创建时间（`dcterms:created`），用 `core_props.py fix` 改回原值。在 Word 外改过 zip 后，用 `core_props.py touch` 更新修改时间和修订次数。
- Word 打开文档时会重建目录（TOC）。`docx_text_compare.py` 把 TOC 段落单独列出，不算正文差异。

## 4. Word 导出 PDF

### SVG 文字的步进被取整
- **现象**：同一个标签里，字母逐个漂移，最多约 0.5 pt。
- **原因**：Word 先把 SVG 转成自己的图元，每个字的步进都被取整。
- **处理**：`prep_word_svgs.py` 给每个 `<text>` 写入按字体步进算出的逐字 x。
- **检测**：`svg_glyph_fit.py`，残差中位数约 0.01 pt；不处理时为 0.1–0.5 pt。

### 字号按局部单位取整
- **现象**：SVG 里写 `font-size="9.3333"`，Word 的 PDF 里仍是 Tf 8.64（6.75 pt）。Word 把字号取整到文字自身坐标系的整数单位。
- **处理**：`prep_word_svgs.py` 把非整数字号的文字改在 1/m 的局部单位里画：font-size 和 `x` 乘 m，transform 末尾加 `scale(1/m)`，m 取 2–12 中使字号成为整数（误差 ≤ 0.005）的最小值，且局部字号 ≤ 160。实测 9.3333 × 3 = 28 → 7.01/6.99 pt，10.6667 × 3 = 32 → 8.003 pt，上标 6.2222 × 9 = 56 → 4.667 pt。
- **上限**：m = 100（局部字号 933）时 Word 把文字整体转成曲线（表单里没有 BT），所以不能用大倍数凑整。
- **检测**：PDF 里图内 span 的字号。

### 旋转文字被转成曲线
- **现象**：竖排轴标题等旋转文字在 PDF 里是轮廓，不是文字。
- **原因**：Word 只把旋转角正好是 90° 整数倍的文字保留为文字。PowerPoint 写的 −90° 矩阵带 −1.8e-16 的余弦，Word 就当成斜排处理（单独测试：同样的文字写成 `matrix(0 -1 1 0 …)`、`rotate(-90)` 或 +90° 都保留为文字）。加了 `scale(1/m)` 的元素碰巧也保留为文字，但没有这一项的仍转曲线。
- **处理**：`prep_word_svgs.py` 把矩阵里的浮点噪声写成 0。修正后核验 ±90° 文字是否仍为可检索的字形。
- **不可处理**：其他角度（如 −48°、−55° 到 −61°）Word 一律转成曲线。试过 matrix/rotate 两种写法、局部字号 8–160、有无逐字 `x`、外包 `<g>`，结果都一样。外观不变，交付时说明即可。
- **检测**：按角度统计 PDF 里旋转 span 的字形数（`span["dir"]`），与 SVG 里同角度可见文字的字数比较。`svg_glyph_fit.py` 只比对不旋转的文字，旋转文字两边都排除。

### 描边下限、坐标网格、曲线变粗糙
- **现象**：按 SVG 声明的尺寸算，比约 0.872 pt 细的描边都输出成 0.872 pt（0.48 pt 的图框和刻度粗了 1.8 倍）；文字和图形坐标被取整到约 0.4 pt 的网格；曲线折线化。
- **处理**：`prep_word_svgs.py --k 8`。把声明宽高设成版面尺寸的 8 倍（viewBox 不变），下限变成 0.109 pt，网格误差也缩小 8 倍。实测所有细线都输出为 0.48 pt，字形残差从 ≤0.455 pt 降到约 0.014 pt；Word 的整体摆放也更准（k = 1 时偏 0.3–0.4 pt）。
- **副作用**：Word 合并重复图片 XObject 的方式变了，照片复原脚本要处理同一 SVG 里重复出现的图片（已处理）。
- **检测**：`pdf_audit.py` 的 strokes 部分，`at ~0.872 pt` 应为 none。

### 照片被重采样到约 200 dpi
- **现象**：不论导出选项和“不压缩图像”设置如何，照片都约 200 dpi。
- **处理**：`upres_pdf_photos.py`。从 docx 的 SVG 里取原图，按裁剪框裁好，用像素比对确认后替换图像数据。
- **注意**：同一张图片在一张 SVG 里画了多次时（如三个 panel 用同一张快照），其匹配不能用来推断摆放位置，脚本已跳过这种情况。
- **检测**：脚本报告 N/N；`pdf_audit.py` 的 photos 部分。

### 列表编号后的制表符用 Arial
- **现象**：编号列表编号后的制表符画成 ArialMT 或 Arial-BoldMT 的空格。
- **原因**：改编号字体、段落标记字体、样式、docDefaults 都无效（试了 5 种改法）。正文里普通的制表符没有这个问题。
- **处理**：`pdf_space_font_swap.py --from Arial --to <主字体>`，把只画空格的文本对象换成同页已有的主字体（简单编码、含空格宽度）；同页没有就从别页借用。渲染结果不变。
- **副作用**：MuPDF 抽取文字时可能多出或少掉一个换行（实例中 p53 的 "1." 后多了换行），渲染和结构标签都不变。
- **检测**：`pdf_audit.py` 里不再有 Arial；`pdf_render_diff.py` 显示前后没有差异。

### 公式缺字与嵌入字体名不符
- 公式字体不做系统补字：Latin Modern Math 缺 U+02C9 时重音会消失，应核对源文本后换为字体支持的组合符号 U+0305。修正前后核验公式与视觉位置。
- 曾发现 PDF 字体资源名为 Graphik，但其嵌入字体程序实际是 Arial，影响图内希腊字母。`pdf_audit.py` 可报告字体程序名不匹配；代码页原因尚待隔离测试，不能未经验证修改或重装字体。
- Word 导出应检查 PDF `/Lang`、书签和链接；导出后比较链接目标，而不是仅比较数量。书签使用 `CreateBookmarks=1` 生成标题书签。2026-12-10 合成测试中正文样式的 `w:lang` 已设为 `en-US`，但导出的 PDF `/Lang` 仍为 `zh`：仅设置文档样式不保证 PDF 语言正确，此行为的 Office 内部原因未确认。在已核实单一英语、无签名/加密时，可显式用 `word_export_pdf.py --keep-word-pdf raw.pdf` 并保留 Word 直接导出件；只增量改 catalog 的 `/Lang`，重开逐对象及原始流核对。合成稿 300 dpi 渲染不变，不能外推至其他导出设置或多语言稿。

### 其他
- 图内文字按字形编号写出，MuPDF 提取得到 U+0020（字形编号 > 3），所以不能检索。`svg_glyph_fit.py` 正是靠这一点从页面上挑出图内字形。
- Word 会在个别图里加一条看不见的内部描边：k = 1 时 6.2 pt，k = 8 时 0.78 pt，看不出来。

## 5. PDF 后处理

- PyMuPDF 1.28 保存时，文件头会写 `% Written by MuPDF` 注释行；只要有嵌入文件（Word 365 会把每个公式的 MathML 存成附件），还会强制写入 `/PageMode /UseAttachments`，阅读器一打开就弹出附件面板。保存前改设置会被覆盖，所以要在保存后按等长字节抹掉注释、恢复原 PageMode。本技能的 PDF 脚本都已这样做。
- 后处理脚本按顺序运行：`upres_pdf_photos.py` 必须用 Word 刚导出的 PDF，然后才运行 `pdf_space_font_swap.py`。每一步都用 `pdf_audit.py --ref` 和 `pdf_render_diff.py` 证明只改了该改的地方。

## 6. 环境与进程

- 字体注册后，在运行 Office 的同一账户中核对实际使用的字体。
- **Word**：用户开着 Word 时不要自动化。脚本会先检查 WINWORD.EXE，结束时只 `Quit()` 自己的实例，并核对 PID 已退出。重试 COM 脚本前，检查有没有残留的 PowerShell 或 Word 进程，只按记录的 PID 结束。
- **PowerPoint**：只有一个实例，可能就是用户正开着的那个。只用 `Presentations.Open(副本, ReadOnly=True, Untitled=False, WithWindow=False)` 打开副本，只关闭这个副本，不调用 `Quit()`。Codex 沙盒里可能报 `CO_E_SERVER_EXEC_FAILURE`。
- **改 PPTX 或 DOCX 的 zip**：除改动的部件外，其余条目按原字节和原压缩方式写回。改写 XML 时保持原来的换行和编码。
- **`Documents.Add()` 套用 Normal.dotm**：用户的 Normal.dotm 可能带着稿件模板的正文、页眉、分栏和固定行距。自动化测试时新文档先 `Content.Delete()`，设单栏、页边距，`ParagraphFormat.LineSpacingRule = 0`（单倍），否则固定行距会裁掉行内图片。
