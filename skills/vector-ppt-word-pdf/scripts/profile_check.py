"""Compare the default profile with profiles/style.md or explicit --rules paths."""
import argparse
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from house_profile import load_profile  # noqa: E402

CN_NUM = r"(\d+(?:\.\d+)?)"


def grab(pattern, text, name, errors, cast=float, group=1):
    m = re.search(pattern, text, re.S)
    if not m:
        errors.append(f"rules: cannot find {name} (pattern {pattern!r})")
        return None
    v = m.group(group)
    return cast(v) if cast else v


def section(text, start, stop):
    i = text.find(start)
    j = text.find(stop, i + 1) if i >= 0 else -1
    return text[i:j] if i >= 0 and j > i else ""


def series_table(s4, errors):
    m = re.search(r"等间距取色：(.*?)；多于 6 条", s4, re.S)
    if not m:
        errors.append("rules: cannot find the series pick list")
        return {}
    out = {}
    for part in m.group(1).split("；"):
        mm = re.fullmatch(r"\s*(\d+)\s*条取\s*(?:第\s*)?([\d、–]+)\s*色?\s*", part)
        if not mm:
            errors.append(f"rules: unreadable series rule: {part}")
            continue
        n, picks = mm.group(1), mm.group(2).rstrip("色")
        if "–" in picks:
            a, b = picks.split("–")
            out[n] = list(range(int(a), int(b) + 1))
        else:
            out[n] = [int(x) for x in picks.split("、")]
    if set(out) != set('23456') or any(len(v) != int(k) for k, v in out.items()):
        errors.append('rules: incomplete series table (expected 2 through 6)')
    return out


def check(rules_path, prof):
    try:
        text = Path(rules_path).read_text(encoding="utf-8-sig")
    except OSError as exc:
        return [f'{rules_path}: {exc}'], []
    errors, rows = [], []
    s4 = section(text, "## 4. 绘图", "## 5. ")
    if not s4:
        return [f"{rules_path}: section 4 not found"], rows
    f, c, w = prof["figure"], prof["colour"], prof["word"]

    def cmp(name, rule, value):
        if rule is None:
            errors.append(f'{name}: rule not verified')
            return
        ok = (abs(float(rule) - float(value)) < 1e-9) if isinstance(rule, (int, float)) and isinstance(value, (int, float)) else (rule == value)
        rows.append((name, rule, value, ok))
        if not ok:
            errors.append(f"{name}: rules {rule!r} vs profile {value!r}")

    cmp("font", grab(r"显式设为 \*\*(.+?) " + CN_NUM + r" pt\*\*", s4, "font", errors, cast=None), prof["fonts"]["text"])
    cmp("font_pt", grab(r"显式设为 \*\*.+? " + CN_NUM + r" pt\*\*", s4, "font size", errors), f["text_pt"]["default"])
    cmp("semibold", grab(r"需要加粗的地方用 (Graphik Semibold|[^，。]+?)，", s4, "semibold face", errors, cast=None), prof["fonts"]["semibold"])
    cmp("math_font", grab(r"公式和数学符号用 ([^。，]+)。", s4, "math font", errors, cast=None), prof["fonts"]["math"])
    cmp("panel_label_font", grab(r"\| panel 编号 \| (.+?) 小写", s4, "panel label font", errors, cast=None), f["panel_label"]["font"])
    cmp("axis_pt", grab(r"坐标轴和刻度线 " + CN_NUM + " pt", s4, "axis width", errors), f["line_pt"]["axis"])
    cmp("data_pt", grab(r"数据曲线 " + CN_NUM + " pt", s4, "data width", errors), f["line_pt"]["data"])
    cmp("tick_major_pt", grab(r"主刻度 " + CN_NUM + " pt", s4, "major tick", errors), f["tick_len_pt"]["major"])
    cmp("tick_minor_pt", grab(r"次刻度 " + CN_NUM + " pt", s4, "minor tick", errors), f["tick_len_pt"]["minor"])
    cmp("pad_tick_label_pt", grab(r"刻度文字距刻度 " + CN_NUM + " pt", s4, "tick label pad", errors), f["pad_pt"]["tick_label"])
    cmp("pad_axis_title_pt", grab(r"轴标题距刻度文字 " + CN_NUM + " pt", s4, "axis title pad", errors), f["pad_pt"]["axis_title"])
    pa = re.search(r"\| 单图 \| 按内容 \| " + CN_NUM + r" × " + CN_NUM + " cm", s4)
    if pa:
        cmp("plot_area_cm", [float(pa.group(1)), float(pa.group(2))], [float(x) for x in f["plot_area_cm"]["standard"]])
    else:
        errors.append("rules: cannot find the single-plot area")
    cmp("total_width_cm", grab(r"\| 每行 3 栏.*?\| " + CN_NUM + r" cm \|", s4, "total width", errors), f["layout"]["total_width_cm"])
    cmp("slide_width_cm", grab(r"页宽一律 " + CN_NUM + " cm", s4, "slide width", errors), f["layout"]["slide_width_cm"])
    cmp("axis_range", "major_ticks" if "都从主刻度开始、在主刻度结束" in s4 else None, f["axis_range"])

    pal = grab(r"\| 颜色 \| 六色 `([0-9A-Fa-f ]+)`", s4, "palette", errors, cast=None)
    if pal:
        cmp("palette", [x.upper() for x in pal.split()], [x.upper() for x in c["palette"]])
    table = series_table(s4, errors)
    for n, picks in table.items():
        cmp(f"series_pick[{n}]", picks, c["series_pick"].get(n))
    cmp("grey", grab(r"灰色只有一种 `([0-9A-Fa-f]{6})`", s4, "grey", errors, cast=lambda s: s.upper()), c["grey"].upper())
    cmp("near_black_L", grab(r"L < " + CN_NUM, s4, "near black", errors), c["near_black_L"])
    tint = grab(r"浅色底每种颜色只有一档：" + CN_NUM + " %", s4, "tint", errors)
    if tint is not None:
        cmp("tint_fraction", tint / 100, c["tint_fraction"])
    cmp("raster_third", grab(r"第 3 色用浅青 `([0-9A-Fa-f]{6})`", s4, "raster third colour", errors, cast=lambda s: s.upper()), c["raster_palette"][2].upper())

    size = grab(r"所有文字[^\n]*显式设为 \*\*[^\n]+? " + CN_NUM + r" pt\*\*", s4, 'all text', errors)
    for role in ('tick', 'axis_title', 'legend', 'annotation', 'title', 'panel_label'):
        cmp('text_pt.' + role, size, f['text_pt'].get(role))
    cmp('bold_face', grab(r'需要加粗的地方用 ([^，。]+)，', s4, 'bold face', errors, cast=None), f['bold_font'])
    cmp('missing_glyphs', 'system_fallback' if '主字体缺字时由系统字体补' in s4 else None, prof['fonts']['missing_glyphs'])
    cmp('math_missing_glyphs', 'forbidden' if '公式里的字符必须是公式字体里有的' in s4 else None, prof['fonts']['math_missing_glyphs'])
    cmp('layout.single', 'content_width_left_aligned' if '单图按内容宽度放在页面左侧，不拉伸' in s4 else None, f['layout']['single'])
    two = re.search(r'\| 每行 2 栏[^\n]*?\| [\d.]+ cm \| '+CN_NUM+' × '+CN_NUM+r' cm，与每行 3 栏用同一网格，只占前两栏，不放大铺满', s4)
    cmp('layout.two_columns', 'three_column_grid' if two else None, f['layout']['two_columns'])
    cmp('plot_area_two_columns', [float(t) for t in two.groups()] if two else None, f['plot_area_cm']['standard'])
    cmp('layout.two_columns_width', grab(r'\| 每行 2 栏[^\n]*?\| '+CN_NUM+' cm',s4,'two columns width',errors),f['layout']['total_width_cm'])
    grid = re.search(r'\| 每行 3 栏[^\n]*?\| [\d.]+ cm \| '+CN_NUM+' × '+CN_NUM+' cm',s4)
    cmp('plot_area_three_columns', [float(t) for t in grid.groups()] if grid else None, f['plot_area_cm']['standard'])
    cmp('tick_width', grab(r'坐标轴和刻度线 ' + CN_NUM + ' pt', s4, 'tick width', errors), f['line_pt']['tick'])
    cmp('max_columns', grab(r'每行最多 ' + CN_NUM + ' 栏', s4, 'columns', errors), f['layout']['max_columns'])
    cmp('panel_case', 'lower' if '小写 a、b、c' in s4 else None, f['panel_label']['case'])
    cmp('panel_position', 'top-left' if 'panel 左上角' in s4 else None, f['panel_label']['position'])
    cmp('background', 'transparent' if '页面、图层、图例和文字框底色全部透明' in s4 else None, f['background'])
    cmp('opaque', True if '默认不透明' in s4 else None, c['opaque'])
    cmp('black', '000000' if '坐标轴、刻度、误差棒、等值线用纯黑' in s4 else None, c['black'])
    pair = re.search(r'两组对比用[^\n]*?`([A-F0-9]{6})`、`([A-F0-9]{6})`', s4)
    cmp('pair', list(pair.groups()) if pair else None, [c['palette'][i-1] for i in c['pair']])
    cmp('bars.1', [c['palette'][0]] if '1 组蓝' in s4 else None, c['bars']['1'])
    cmp('bars.2', list(pair.groups()) if pair and '2 组蓝 + 红' in s4 else None, c['bars']['2'])
    cmp('bars.3', [pair[1], c['grey'], pair[2]] if pair and '3 组蓝 + 灰 + 红' in s4 else None, c['bars']['3'])
    if pal:
        raster = pal.split()
        raster[2] = grab(r'第 3 色用浅青 `([0-9A-Fa-f]{6})`', s4, 'raster palette', errors, cast=None)
        cmp('raster_palette', raster, c['raster_palette'])
    s47 = section(text, "### 4.7 Word 稿件排版", "## 5. ")
    if s47:
        cmp("word.page", grab(r"默认结构：(\w+)，", s47, "paper", errors, cast=None), w["page"]["size"])
        cmp("word.margin_cm", grab(r"边距 " + CN_NUM + " cm", s47, "margin", errors), w["page"]["margin_cm"])
        cmp("word.body_font", grab(r"正文 ([^，\n]+?) " + CN_NUM + " pt", s47, "body font", errors, cast=None), w["font"])
        cmp("word.body_pt", grab(r"正文 [^，\n]+? " + CN_NUM + " pt", s47, "body size", errors), w["body"]["pt"])
        cmp("word.line_pt", grab(r"行距至少 " + CN_NUM + " pt", s47, "line pitch", errors), w["body"]["line_pt"])
        cmp("word.after_pt", grab(r"段后 " + CN_NUM + " pt", s47, "space after", errors), w["body"]["after_pt"])
        cmp("word.line_numbers", grab(r"每 " + CN_NUM + " 行一个行号", s47, "line numbers", errors), w["line_numbers"]["count_by"])
        cmp("word.caption_pt", grab(r"图题、表题 " + CN_NUM + " pt", s47, "caption size", errors), w["caption"]["pt"])
        cmp("word.accent", grab(r"强调色 `([0-9A-Fa-f]{6})`", s47, "accent", errors, cast=lambda s: s.upper()), w["accent"].upper())
        cmp("word.lang", grab(r"文档语言 ([A-Za-z-]+)", s47, "language", errors, cast=None), w["lang"])
        cmp('word.body.line', 'atLeast' if '行距至少' in s47 else None, w['body']['line'])
        cmp('word.body.snap_to_grid', False if '不对齐网格' in s47 else None, w['body']['snap_to_grid'])
        cmp('word.caption.semibold', True if re.search(r'图题、表题 [\d.]+ pt Semibold', s47) else None, w['caption']['semibold'])
        cmp('word.caption.colour', 'accent' if re.search(r'图题、表题[^。；]*强调色', s47) else None, w['caption']['colour'])
        cmp('word.revisions', {'text_edits':'tracked', 'author':'', 'formatting':'untracked', 'figures':'untracked'} if '改文字用修订、作者名留空；格式调整和换图不留修订' in s47 else None, w['revisions'])
        cmp("pdf.bookmarks", True if "PDF 生成书签" in s47 else None, prof["pdf"]["bookmarks"])
    else:
        errors.append("rules: section 4.7 not found")
    return errors, rows


def builtin_rules():
    return [Path(__file__).resolve().parents[1] / 'profiles' / 'style.md']


def require_default_rules(paths=None):
    """Application gate. Compare the shipped default, not legitimate project overrides."""
    if paths is None:
        paths = builtin_rules()
    if not paths:
        raise ValueError('no global rule files; default not verified')
    prof = load_profile('default'); result = []
    for path in paths:
        errors, rows = check(path, prof)
        if errors or not rows:
            raise ValueError(f'default profile not verified against {path}: '+ '; '.join(errors or ['zero comparisons']))
        result.append(len(rows))
    return result


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--rules", nargs="*")
    ap.add_argument("--profile", default="default")
    a = ap.parse_args()

    rules = a.rules if a.rules is not None else builtin_rules()
    if not rules:
        ap.error('no rule files: zero comparisons cannot pass')
    prof = load_profile(a.profile)
    bad = 0
    for r in rules:
        try:
            errors, rows = check(r, prof)
        except (KeyError, IndexError, TypeError, ValueError) as exc:
            errors, rows = [f'invalid or incomplete rule/profile: {exc}'], []
        if not rows and not errors:
            errors = ['zero comparisons']
        print(f"== {r}: {len(rows)} values compared, {len(errors)} problem(s)")
        for e in errors:
            print("   MISMATCH", e)
        bad += len(errors)
    print('ok: compared fields only (profile settings not specified in section 4 are outside this check)' if not bad else 'profile/rule check incomplete or mismatched; do not proceed')
    sys.exit(1 if bad else 0)


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main()
