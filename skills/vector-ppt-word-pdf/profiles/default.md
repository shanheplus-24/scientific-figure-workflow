# 默认样式

图稿和 Word 版式由[内置规范](style.md)与 `default.json` 一起定义。运行 `python scripts/profile_check.py` 对照检查。项目调整应另存为继承 default 的配置。

## 各段来源

| 段 | 内容 | 来源 |
| --- | --- | --- |
| `fonts` | 图内文字 Graphik，Graphik Semibold 加粗（不用 Bold，不用合成加粗），Latin Modern Math 公式；缺字由系统字体补（`system_fallback`），公式里不允许缺字（`forbidden`） | §4.2 字体行 |
| `figure.text_pt` | 所有文字 7 pt | §4.2 |
| `figure.panel_label` | Graphik Semibold、小写、左上角 | §4.2 panel 编号 |
| `figure.line_pt` | 坐标轴、刻度 0.8 pt，数据曲线 1.0 pt；柱子描边、误差棒 0.5 pt | §4.2 线宽；后两项是 `nature-figure` 的默认值 |
| `figure.tick_len_pt`、`pad_pt` | 主刻度 3 pt、次刻度 1.5 pt；刻度文字距刻度 3.5 pt、轴标题距刻度文字 4 pt | §4.2 |
| `figure.axis_range` | `major_ticks`：坐标轴从主刻度起止。本技能只报告不符合的轴，不自动改；有数据的建议重绘 | §4.2；内置默认值 |
| `figure.plot_area_cm` | 4.0 × 3.6 cm | §4.3 |
| `figure.layout` | 页宽 18 cm、每行最多 3 栏；2 栏时按 4.0:3.6 放大铺满；单图按内容宽度靠左，不拉伸 | §4.3 |
| `figure.legend_key_cm` | `null`：不固定图例键长度，按绘图工具默认 | — |
| `figure.superscript_baseline` 等 | PowerPoint 原生上下标的基线偏移（30000 / −25000，即 30 %、−25 %） | §4.4 |
| `colour` | 六色、色带第 3 色 `B0DEDA`、唯一灰 `A9ADBA`、取色表、两组对比 1 + 6、柱子 1/2/3 组、25 % 浅色、近黑 L < 30、默认不透明 | §4.2 颜色规则 |
| `colour.bar_gap_fraction`、`tint_roles` | 柱间距 15 %；浅底的两种用途（暖 = 杏、夜 = 蓝）；不默认使用灰色背景 | 矢量化通用规则和 §4.2，灰色仅用于柱子 |
| `word` | Letter、边距 1.90 cm、行号每 5 行、正文 Harding Text 10 pt 至少 21.2 pt 段后 8 pt、图题表题 9 pt Semibold 强调色 `1D72B2`、en-US、书签等 | §4.7；内置默认值 |
| `text_rules` | 数值与单位之间普通空格、`° N`、` × `、负号 U+2212、约数 `~`、范围 en dash。检查脚本只报告 | 内置默认值 |
| `pdf` | k = 8、描边下限 0.872 pt、照片清晰度 ≥ 0.8、低于 300 ppi 报告、高于 1200 ppi 降到 1200、生成书签、语言 en-US | 内置默认值 |

## 用法

- 脚本用 `--profile default`（不写就是 default）或 `--profile <项目名>`，也可以给 JSON 路径。
- 项目配置用 `"extends": "default"`，只写不同的项；值为 `null` 表示这一项不固定，按原稿或工具默认。
- 查看合并后的完整配置：`python scripts/house_profile.py <名称>`。
