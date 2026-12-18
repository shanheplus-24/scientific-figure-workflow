# 配色与版式

## 配置与优先级

`profiles/default.json` 对应内置样式。用 `scripts/profile_check.py` 核对默认值，项目覆盖项单独审查。

## 配色

六色为 `1D72B2 25819D 6BB2AD D1B47E EB9E78 C56E6F`。有序系列按 2：1、6；3：1、3、6；4：1、3、4、6；5：1、2、3、5、6；6：1–6 选色，超过六级使用 LCh 短弧插值。同一对象跨 panel 同色。两组对比使用蓝和红；三组柱子使用蓝、`A9ADBA`、红。灰色只用于柱子及其白/黑混合；线条和文字纯色。连续色图使用等距节点和 PCHIP，位图色带第 3 色为 `B0DEDA`。按原意确定色图方向，温度低蓝高红。

`scripts/recolour/palette.py --selftest` 验证调色板；`scripts/recolour/scan_colours.py deck.pptx scan_dir --profile default` 只读清点指定页、形状、颜色、图片及效果。先审阅角色、颜色用途、系列顺序、方向和例外，再用 `scripts/recolour/apply_mapping.py source.pptx approved.json new.pptx`。含有不确定用途的条目不能当作已批准。参考脚本首部的 `indexed_classes` / `indexed_scalar` 格式：已核实色标的单属主索引 PNG 可只改调色板，不改像素索引、透明度和位置；不反推照片光影或任意 RGB 热图的数值。透明度例外应分别绑定到文件中的页及对象。

## 尺寸和样式

依据 profile 设字体、物理字号、绘图区、轴和数据线宽、刻度、背景、panel 编号；默认一律统一，而非保留原稿偏差。PPT 页宽 18 cm；单图按内容靠左，不整体拉伸；二栏按 4.0:3.6 放大，三栏绘图区为 4.0 × 3.6 cm，具体按全局 §4.3 执行。修改绘图区大小时重新映射几何位置，最终文字字号和线宽直接设定为规则值，不随几何缩放。已有轴范围只报告；确需改动时结合数据决定，禁止按推测改变数值。

`scripts/layout/apply_profile.py source.pptx plan.json new.pptx --profile default` 是受限的执行入口。按脚本首部示例给出 `source_sha256`、原坐标框 ID、成员 ID 与角色；二栏另给单个绘图区可用宽度。输出报告核对路径/柱端、物理线宽和字号，不认证表格字形边界、`arcTo` 精确碰撞或整页视觉效果。若配置包含专用字号表，需显式选择图的类别。

## 验收

检查原生对象、颜色及透明度、页尺寸、绘图区、字号、线宽、刻度和图例；绘制前后比较数据点和曲线路径，最后以 PowerPoint 按最终尺寸渲染并检查遮挡、裁切和对齐。不支持的对象、无法解析的主题色、位图重采样和透明度例外逐项记录，不能把扫描成功当成统一完成。
