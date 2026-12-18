# Scientific Figure Workflow · 科研绘图与论文排版

把科研图从数据或矢量文件带到论文终稿。你可以从一张 SVG 开始，在 PowerPoint 里单独修改坐标轴、曲线和标注，再把图放进 Word，检查导出的 PDF 有没有丢字、线条变粗或照片变糊。已有图稿或文稿时，可以只用其中一步。

**[下载整套技能](https://github.com/shanheplus-24/scientific-figure-workflow/archive/refs/heads/main.zip)** · [主技能说明](skills/vector-ppt-word-pdf/SKILL.md) · [图稿和 Word 规范](skills/vector-ppt-word-pdf/profiles/style.md) · [常见导出问题](skills/vector-ppt-word-pdf/references/pain-points.md)

## 直接给一个文件

在 Codex 或 Claude 中附上科研图稿或稿件，技能会判断起点。默认把 PNG、SVG 或 EMF 做成 PPTX，把 Word 主稿或补充材料排成新的 DOCX 并导出 PDF。只需要换字体时，可以说“这篇用 Times New Roman，图中文字不变，只给我 Word”。

[自动处理、脚本路径与命令示例](skills/vector-ppt-word-pdf/references/automatic.md) · [输入识别程序](skills/vector-ppt-word-pdf/scripts/auto_process.py)

```powershell
python -B "./skills/vector-ppt-word-pdf/scripts/auto_process.py" "./Input/paper.docx" --project "."
```

Word 默认 Harding Text。用 `--word-font "Graphik"` 可只对当前文稿换字体。生成文件放在 `Output/`，识别清单与核验结果放在 `Validation/workflow-*/`。本机项目配置和字体路径请保存在仓库外。

## 从手头的文件开始

| 你已有的文件 | 可以做什么 | 使用的技能 |
| --- | --- | --- |
| 实验数据、Python 或 R 脚本 | 绘制单图或多面板图，检查对齐、标注碰撞和最终尺寸 | [nature-figure](skills/nature-figure/SKILL.md) |
| Origin 项目 | 在 Origin 中修改原生图，保留数据关联，交付 OPJU 和 PDF | [origin-figure](skills/origin-figure/SKILL.md) |
| PNG 科研图 | 本地 OCR、坐标轴、实色柱形和单值曲线重建。复杂区域保留原像素，按原图复核 | [像素重建](skills/vector-ppt-word-pdf/scripts/vectorize/png_rebuild.py) |
| SVG、EMF 或含这些图片的 PPTX | 把支持的文字与几何对象重建为 PowerPoint 原生对象 | [vector-ppt-word-pdf](skills/vector-ppt-word-pdf/SKILL.md) |
| 原生 PPT 图稿 | 清点颜色，根据已确认的对象角色统一字体、线宽、面板尺寸和系列配色 | 同上 |
| Word 主稿、补充材料或 PDF | 插图、统一段落版式，检查公式、字体嵌入、书签、链接和照片分辨率 | 同上 |

另有 [nature-shared](skills/nature-shared/SKILL.md) 提供共享参考资料。请保留四个目录的相对位置。

### 可以直接这样调用

> 请用 `$vector-ppt-word-pdf` 把这张 SVG 转成可编辑的 PPTX。保留文字、上下标和渐变，按原始尺寸对照检查，列出仍是位图的部分。

> 请用 `$nature-figure` 处理这份 CSV，用 Python 画三栏图，并为后续 Word 稿件准备交接 SVG。

> 请用 `$vector-ppt-word-pdf` 只检查这份 PDF，逐页列出缺字、字体替换、照片分辨率和书签问题，保留原文件。

## 内置版式

图稿、配色和 Word 版式随技能一起下载，无需导入其他电脑的全局指令。

| 项目 | 默认值 |
| --- | --- |
| 图中文字 | Graphik 7 pt，强调与小写面板编号用 Graphik Semibold，公式和数学符号用 Latin Modern Math |
| 系列颜色 | 从低到高依次为 `#1D72B2`、`#25819D`、`#6BB2AD`、`#D1B47E`、`#EB9E78`、`#C56E6F`。两组对比用首尾两色 |
| 尺寸与线条 | 标准绘图区 4.0 × 3.6 cm，整组宽 18 cm。两栏等比例放大，最多三栏。坐标轴和刻度 0.8 pt，数据线 1.0 pt |
| Word 正文 | Letter，页边距 1.90 cm，Harding Text 10 pt，行距至少 21.2 pt，段后 8 pt，每 5 行标行号 |
| 图题与表题 | Harding Text Semibold 9 pt，强调色 `#1D72B2`。文档语言默认 en-US，PDF 从标题生成书签 |
| 输出 | 科研数据图默认导出矢量 PDF。进入 PPT 或 Word 时另存交接 SVG。按要求导出透明 PNG 时用 600 dpi |

[默认配置说明](skills/vector-ppt-word-pdf/profiles/default.md)列出具体字段。照片、显微图和密集热图中的位图部分保留像素，可移动或替换。重建的自由曲线可编辑形状，不带可回算的 Excel 数据。

## 换电脑安装

完整流程适用于 **Windows 64 位、Python 3.13、桌面版 PowerPoint 和 Word**。使用 Origin 或 R 时另行准备对应软件。字体、Office、Python 和项目数据均需自行准备。

### 1. 下载并校验

把上面的 ZIP 解压到长期保留的目录。也可以执行 `git clone https://github.com/shanheplus-24/scientific-figure-workflow.git`。在含有 `install.ps1` 的仓库根目录打开 PowerShell。

```powershell
python -B .\check_bundle.py --files-only
```

此步只用 Python 标准库。SHA-256 清单用于检查缺失或改动，不提供签名验证。

### 2. 连接客户端

```powershell
.\install.ps1 -Client Both -WhatIf
.\install.ps1 -Client Both
```

只用一个客户端时把 `Both` 换成 `Codex` 或 `Claude`。脚本在对应的技能目录建立 Windows 目录链接，两个客户端共用一份源码。可用 `-CodexRoot` 和 `-ClaudeRoot` 指定实际技能根目录。脚本不改全局指令、注册表或字体。同名条目指向其他位置时会停止，先核对旧版和项目配置。

保留下载目录，重新打开客户端会话，确认能找到 `vector-ppt-word-pdf`。采用 Git 管理时，可在仓库根目录用 `git pull --ff-only` 更新，再运行完整性检查。解压版更新时先保留旧目录，核对链接目标之后再切换。

### 3. 准备依赖和字体

在选定的 Python 3.13 虚拟环境中运行以下命令。

```powershell
python -m pip install -r .\requirements-windows.txt
```

使用有授权的 Harding Text、Graphik 和 Latin Modern Math，并确认 Office 可识别。Python 绘图默认从 Windows 字体目录读取。若字体位于其他位置，请在当前 PowerShell 中指定实际路径。下方示例使用用户字体目录。

```powershell
$fonts = Join-Path $env:LOCALAPPDATA 'Microsoft\Windows\Fonts'
$env:NATURE_FIGURE_GRAPHIK_DIR = $fonts
$env:NATURE_FIGURE_MATH_FONT = Join-Path $fonts 'latinmodern-math.ttf'
python -B .\check_bundle.py
```

绘图程序查找 `Graphik-Regular.ttf`、`Graphik-RegularItalic.ttf`、`Graphik-Semibold.ttf` 和 `Graphik-SemiboldItalic-2023.ttf`。不同发行版本的文件名可能有差异，请核对字体版本与 [house_layout.py](skills/nature-figure/scripts/house_layout.py) 的映射。环境变量只对当前进程及其子进程生效，客户端使用的解释器也需要能找到依赖和字体。

### 4. 恢复自己的项目设置

项目配置保存在仓库外，更新技能时可以继续使用。将继承 `default` 的 JSON 放入独立目录。例如，`sample.json` 只给特定项目设置图例键宽度。

```json
{
  "name": "sample",
  "extends": "default",
  "figure": { "legend_key_cm": 0.25 }
}
```

```powershell
$env:SCIENTIFIC_FIGURE_PROFILES = Join-Path $HOME 'figure-profiles'
python -B .\skills\vector-ppt-word-pdf\scripts\house_profile.py sample
```

将上面的目录改成备份所在位置。支持 `--profile` 的工具可按名称选取项目，也可以直接传 JSON 路径。Word 排版支持单次指定字体。项目设置不会自动上传，新电脑需要单独迁移这些文件。

### 共用一份本机配置

如果把四个技能安装在已有的共享 `skills` 目录，可以在它旁边建立 `skill-profiles/scientific-figure-workflow/`。把项目 JSON 和可选的 `fonts.json` 放在那里，两个客户端都从技能的真实路径定位文件。`fonts.json` 支持 `graphik_dir`（字体目录）与 `math_font`（数学字体文件），值须为完整路径。仓库默认忽略这个本机目录。

环境变量优先于本机配置。未设置 `SCIENTIFIC_FIGURE_PROFILES` 时，按名称查找的项目配置会自动使用上述目录。`default` 始终使用内置规范。`fonts.json` 只声明路径，不注册字体。请勿把本机配置加入公开提交。

## 验证范围

```powershell
python -B .\verification\run_offline_acceptance.py .\local-acceptance
```

请使用新的输出目录。离线测试覆盖矢量转换、配色和尺寸、Word 文档结构、照片恢复与 PDF 检查。它跳过需要 PowerPoint 的用例。正式处理稿件前，用目标电脑的 Office 试做一页，检查公式、图例、色标接缝、文字检索和书签。含照片的稿件应分别核对 PPT 到 SVG、DOCX 到 PDF 两次转换的像素。

需要人工确认的情形包括复杂 OLE 对象、含特殊分节或受保护内容的 Word 文档、斜排文字以及照片和文字被合并成同一位图的页面。详细说明见[矢量转换](skills/vector-ppt-word-pdf/references/vectorize.md)、[配色与布局](skills/vector-ppt-word-pdf/references/colour-layout.md)和 [Word 排版](skills/vector-ppt-word-pdf/references/word-layout.md)。

## 来源与许可

`nature-figure` 和 `nature-shared` 源自 [Yuan1z0825/nature-skills](https://github.com/Yuan1z0825/nature-skills/tree/35eb0bcd33a5d2239620db29dc00d825faa4d5c0)，对应的[上游许可](LICENSES/nature-skills-Apache-2.0.txt)随仓库提供。本套件调整了绘图样式、导出规则、校验逻辑及相关文档。未收录第三方示例图库、脚本或数据集，保留了 [figures4papers 来源说明](skills/nature-figure/assets/figures4papers/THIRD_PARTY_NOTICES.md)。上游许可仅适用于其覆盖的内容。
