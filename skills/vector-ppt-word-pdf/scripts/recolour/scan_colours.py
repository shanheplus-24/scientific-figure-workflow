"""Colour inventory of a native-shape deck, plus a draft mapping file to confirm by hand.

usage: python scan_colours.py <deck.pptx> <out_dir> [--profile default] [--slides 1,3-5] [--neutral-C 8]

Writes to <out_dir> (read-only on the deck):
  inventory.json      every colour use (slide, part, owner shape id / name / group chain, role, geometry kind, source
                      element, resolved hex, alpha, box in cm, text), per-colour summary, pictures, effects, gradients
  colour_uses.tsv     one row per colour use (for filtering in a spreadsheet)
  colours.tsv         one row per resolved colour: uses by role, slides, alpha values, CIELAB L C h, class, nearest
                      palette colour and delta E, suggestion
  mapping_draft.json  source-bound input for apply_mapping.py. Grey never maps globally to grey. Identifiable axis,
                      tick, contour and error-bar strokes receive scoped black rules. Other semantics need review.
Classes: black / near-black (all L below the profile threshold) / white / palette / grey / chromatic.
Roles: fill, line, text, grad (fill gradient stop), lgrad (line gradient stop), text-line, text-grad, text-highlight,
effect, patt, blip (duotone / clrChange), style-fill / style-line / style-effect / style-font (p:style references),
background, group-fill, bullet, table-fill, table-line.
"""
import argparse
import collections
import csv
import io
import hashlib
import json
import re
import sys
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import numpy as np

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))

from house_profile import load_profile  # noqa: E402
from recolour import palette as pl  # noqa: E402
from recolour.deck import (NS, A, P, R, Deck, colour_uses, deck_parts, shape_boxes, box_cm, cnv, ln,  # noqa: E402
                           owner_chain, load_exceptions)


def geom_kind(owner):
    if owner is None:
        return ""
    tag = ln(owner)
    if tag == "pic":
        return "pic"
    if tag == "graphicFrame":
        return "graphicFrame"
    if tag == "grpSp":
        return "group"
    sp = owner.find("p:spPr", NS)
    if sp is None:
        return tag
    pg = sp.find("a:prstGeom", NS)
    if pg is not None:
        return "prst:" + pg.get("prst", "")
    cg = sp.find("a:custGeom", NS)
    if cg is not None:
        return "path-closed" if cg.find(".//a:close", NS) is not None else "path-open"
    return tag


def text_near(el):
    """Text of the run (or paragraph / shape) a text colour belongs to."""
    p = el.getparent()
    while p is not None and ln(p) not in ("r", "p", "txBody", "sp"):
        p = p.getparent()
    if p is None:
        return ""
    return "".join(p.itertext() if ln(p) == "r" else p.xpath(".//a:t/text()", namespaces=NS)).strip()[:60]


def classify(hexv, near_black_L, neutral_C, pal, grey):
    L, C, h = pl.lch_of(hexv)
    if hexv == "000000":
        return "black"
    if hexv == "FFFFFF":
        return "white"
    if L < near_black_L:
        return 'near-black'
    if hexv in pal:
        return 'palette'
    if C < neutral_C:
        return "grey"
    return "chromatic"


def picture_info(deck, part):
    from PIL import Image
    data = deck.read(part)
    info = {"part": part, "bytes": len(data)}
    try:
        im = Image.open(io.BytesIO(data))
        info.update(format=im.format, mode=im.mode, size=list(im.size), dpi=im.info.get("dpi"))
        if im.mode in ("1", "L", "LA", "I", "I;16", "F"):
            info["greyscale"] = True
        a = np.asarray(im.convert("RGBA"))
        step = max(1, int(np.sqrt(a.shape[0] * a.shape[1] / 400000)))
        s = a[::step, ::step].reshape(-1, 4)
        vis = s[s[:, 3] > 20, :3].astype(int)
        spread = vis.max(1) - vis.min(1) if len(vis) else np.zeros(0)
        chrom = (spread >= 10) & (vis.min(1) < 250) if len(vis) else np.zeros(0, bool)
        info["chromatic_share"] = round(float(chrom.mean()), 4) if len(vis) else 0.0
        info["has_alpha"] = bool((s[:, 3] < 255).any())
        u = np.unique(vis[chrom], axis=0) if chrom.any() else np.zeros((0, 3))
        info["chromatic_colours"] = int(len(u))
        info.setdefault("greyscale", info["chromatic_share"] < 0.001)
        if 0 < len(u) <= 64:
            info["few_colours"] = ["%02X%02X%02X" % tuple(c) for c in u[:64]]
    except Exception as e:  # noqa: BLE001
        info["error"] = repr(e)
    return info


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("deck"), ap.add_argument("out")
    ap.add_argument("--profile", default="default")
    ap.add_argument("--slides")
    ap.add_argument("--neutral-C", type=float, default=8.0)
    a = ap.parse_args()
    from recolour.deck import slide_set
    prof = load_profile(a.profile)
    col = prof["colour"]
    pal, grey = pl.palette_of(prof), pl.grey_of(prof)
    near_black_L = float(col["near_black_L"])
    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    deck = Deck(a.deck)
    sel = slide_set(a.slides)

    available = {n for n, _ in deck.slides()}
    if not available or (sel is not None and not sel <= available):
        ap.error('empty deck or selection includes absent slides')
    chosen = sorted(available if sel is None else sel)
    for f in ('inventory.json','colour_uses.tsv','colours.tsv','mapping_draft.json'):
        if (out/f).exists():
            ap.error(f'refusing existing inventory or mapping: {out/f}')
    rows, pics, effects, grads = [], [], [], []
    for n, part, host in deck_parts(deck, sel):
        root = deck.xml(part)
        boxes = shape_boxes(root) if part == host else {}
        for u in colour_uses(deck, n, part, boxes, host):
            tag, sid, name = u.chain[0] if u.chain else ("", None, "")
            rows.append({
                "slide": n, "part": part, "owner": tag, "id": sid, "name": name,
                "groups": " > ".join(c[2] or c[1] or "" for c in reversed(u.chain[1:])),
                "role": u.role, "geom": geom_kind(u.owner), "src": u.src, "hex": u.hex,
                "alpha": None if u.alpha is None else round(u.alpha, 4), "approx": u.approx,
                "box_cm": box_cm(u.box), "text": text_near(u.el) if u.role.startswith("text") else ""})
        # Chart parts have no p:sp owners, but can contain DrawingML gradients.
        rels = {r["Id"]: r["abs"] for r in deck.rels(part)}
        for owner in root.iter(P + "sp", P + "cxnSp", P + "pic", P + "grpSp", P + "graphicFrame"):
            bb = boxes.get(owner)
            sid, name = cnv(owner)
            sp = owner.find("p:spPr", NS) if ln(owner) != "grpSp" else owner.find("p:grpSpPr", NS)
            kinds = []
            if sp is not None:
                kinds += [ln(e) for e in sp.findall("a:effectLst/*", NS)]
                kinds += ["effectDag"] if sp.find("a:effectDag", NS) is not None else []
                kinds += [ln(e) for e in sp if ln(e) in ("scene3d", "sp3d")]
            st = owner.find("p:style/a:effectRef", NS)
            if st is not None and st.get("idx", "0") != "0":
                kinds.append(f"effectRef idx={st.get('idx')}")
            kinds += ['text:' + ln(e) for e in owner.findall('p:txBody//a:effectLst/*', NS)]
            if kinds:
                effects.append({"slide": n, "id": sid, "name": name, "effects": kinds, "box_cm": box_cm(bb)})
            if ln(owner) == "pic":
                b = owner.find(".//a:blip", NS)
                if b is not None:
                    media = rels.get(b.get(R + "embed"))
                    pics.append({"slide": n, "id": sid, "name": name, "media": media, "box_cm": box_cm(bb),
                                 "alphaModFix": [e.get("amt") for e in b.findall("a:alphaModFix", NS)],
                                 "blip_adjust": [ln(e) for e in b if ln(e) not in ("extLst", "alphaModFix")],
                                 "srcRect": dict(owner.find(".//a:srcRect", NS).attrib)
                                 if owner.find(".//a:srcRect", NS) is not None else None})
        for gf in root.iter(A + "gradFill"):
            stops = []
            theme = deck.part_theme(host, part)
            from recolour.deck import resolve
            for gs in gf.findall("a:gsLst/a:gs", NS):
                c = next((x for x in gs if ln(x) in ("srgbClr", "schemeClr", "prstClr", "sysClr", "scrgbClr",
                                                     "hslClr")), None)
                hx, al, _ = resolve(c, theme) if c is not None else (None, None, None)
                stops.append([int(gs.get("pos", 0)) / 1e5, hx, al])
            owner = gf.getparent()
            while owner is not None and owner.tag not in (P + "sp", P + "cxnSp", P + "pic", P + "grpSp", P + "bg"):
                owner = owner.getparent()
            chain = owner_chain(gf)
            sid, name = chain[0][1:] if chain else (None, None)
            Ls = [pl.shown_L(h, al) for _, h, al in stops if h]
            grads.append({"slide": n, "part": part, "id": sid, "name": name, "in": ln(gf.getparent()), "stops": stops,
                          "L_min": round(min(Ls), 1) if Ls else None, "L_max": round(max(Ls), 1) if Ls else None,
                          "lin": gf.find("a:lin", NS) is not None, "path": gf.find("a:path", NS) is not None})

    # media analysis in parallel (independent parts)
    media = sorted({p["media"] for p in pics if p["media"]})
    with ThreadPoolExecutor(max_workers=min(8, max(1, len(media)))) as ex:
        minfo = dict(zip(media, ex.map(lambda m: picture_info(deck, m), media)))
    uses_of = collections.defaultdict(list)
    for p in pics:
        uses_of[p["media"]].append(f"s{p['slide']}#{p['id']}")
    for p in pics:
        p["media_info"] = minfo.get(p["media"])
        p["media_used_by"] = uses_of[p["media"]]

    # per-colour summary
    summ = {}
    for r in rows:
        h = r["hex"]
        if h is None:
            continue
        s = summ.setdefault(h, {"uses": 0, "roles": collections.Counter(), "slides": set(), "alpha": set(),
                                "geom": collections.Counter(), "examples": []})
        s["uses"] += 1
        s["roles"][r["role"]] += 1
        s["slides"].add(r["slide"])
        s["geom"][r["geom"]] += 1
        if r["alpha"] is not None:
            s["alpha"].add(round(r["alpha"] * 100))
        if len(s["examples"]) < 6:
            s["examples"].append(f"s{r['slide']} {r['owner']}#{r['id']} '{r['name']}' {r['role']}"
                                 + (f" '{r['text']}'" if r["text"] else ""))
    colours, draft = {}, {}
    for h in sorted(summ, key=lambda k: (-summ[k]["uses"], k)):
        s = summ[h]
        L, Cc, hue = pl.lch_of(h)
        cls = classify(h, near_black_L, a.neutral_C, pal, grey)
        near, dE = pl.nearest(h, pal)
        to, suggest, note = None, None, ""
        if cls in ("black", "white", "palette"):
            to = "keep"
        elif cls == "near-black":
            to = "black"
        elif cls == 'grey':
            note = 'Review the object role: grey is reserved for bars; never convert a neutral globally.'
        else:
            suggest = {"palette": pal.index(near) + 1}
            note = "decide: series / bar / pair / grade / tint / variant (see apply_mapping.py)"
        colours[h] = {"uses": s["uses"], "roles": dict(s["roles"]), "geom": dict(s["geom"]),
                      "slides": sorted(s["slides"]), "alpha_pct": sorted(s["alpha"]),
                      "L": round(L, 1), "C": round(Cc, 1), "h": round(hue, 1), "class": cls,
                      "nearest": near, "dE": round(dE, 1), "examples": s["examples"]}
        draft[h] = {"to": to, **({"suggest": suggest} if suggest is not None else {}), "class": cls,
                    "L": round(L, 1), "C": round(Cc, 1), "h": round(hue, 1), "nearest": f"{near} dE {dE:.1f}",
                    "uses": ", ".join(f"{k} {v}" for k, v in s["roles"].most_common()),
                    "slides": sorted(s["slides"]), **({"note": note} if note else {})}

    unverified = []
    for n, host in deck.slides():
        if n not in chosen:
            continue
        for obj in deck.xml(host).iter(P+'sp',P+'cxnSp',P+'pic',P+'graphicFrame'):
            kinds = []
            if obj.find('./*/p:nvPr/p:ph',NS) is not None: kinds.append('placeholder inheritance')
            if obj.find('p:style',NS) is not None: kinds.append('theme style matrix and effective appearance')
            if obj.find('.//a:grpFill',NS) is not None: kinds.append('group fill inheritance')
            if obj.tag == P+'graphicFrame': kinds.append('graphicFrame rendering')
            if obj.tag == P+'pic': kinds.append('picture semantics and crop')
            if kinds: unverified.append({'slide':n,'id':cnv(obj)[0],'features':kinds})
    unverified += [{'slide':r['slide'],'part':r['part'],'id':r['id'],'role':r['role'],'feature':'unresolved/approximate colour'} for r in rows if r['hex'] is None or r['approx']]
    excs, free = load_exceptions(prof)
    inv = {"unverified":unverified,"deck": str(Path(a.deck).resolve()), "profile": a.profile, "slides": chosen,
           "coverage": "explicit slide/chart colours only; inherited shapes, theme styles, bitmap semantics and rendered appearance unverified",
           "n_uses": len(rows), "n_colours": len(colours), "colours": colours, "uses": rows, "pictures": pics,
           "effects": effects, "gradients": grads,
           "alpha_uses": collections.Counter(f"s{r['slide']} {r['role']}" for r in rows if r["alpha"] is not None),
           "profile_alpha_exceptions": {"structured": len(excs), "free_text": free}}
    (out / "inventory.json").write_text(json.dumps(inv, ensure_ascii=False, indent=1, default=list), encoding="utf-8")
    with open(out / "colour_uses.tsv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0].keys()) if rows else ["slide"], delimiter="\t")
        w.writeheader()
        for r in rows:
            w.writerow({**r, "box_cm": ",".join(map(str, r["box_cm"] or []))})
    with open(out / "colours.tsv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter="\t")
        w.writerow(["hex", "uses", "roles", "slides", "alpha_pct", "L", "C", "h", "class", "nearest", "dE",
                    "examples"])
        for h, c in colours.items():
            w.writerow([h, c["uses"], json.dumps(c["roles"]), ",".join(map(str, c["slides"])),
                        ",".join(map(str, c["alpha_pct"])), c["L"], c["C"], c["h"], c["class"], c["nearest"], c["dE"],
                        " | ".join(c["examples"])])
    rules = []
    for r in rows:
        if (r['id'] and r['role']=='line' and r['name'] and r['hex']
                and re.fullmatch(r'(?i)(?:[xy] )?(?:axis|ticks?|error bars?|contours?)(?: [0-9]+)?', r['name'])):
            rule = {k:r[k] for k in ('slide','part','id','role','hex')}
            rule['to'] = 'black'
            if rule not in rules:
                rules.append(rule)
    mapping = {
        '_how': 'Review selectors and set approved=true. Null decisions block application. Scoped rules match ALL of slide, part, id, role and hex. Targets: keep, black, white, {palette:k}, {series:[i,n]}, {bar:[i,n]}, {pair:i}, {tint:k}; indices are 1-based. Profile exceptions need deck-specific bindings: {slide:n, ids:[...]}, slide only for whole figures, or {absent:true} after review.',
        'approved': False, 'source_sha256': hashlib.sha256(Path(a.deck).read_bytes()).hexdigest(),
        'profile': a.profile, 'profile_sha256': hashlib.sha256(json.dumps(prof, sort_keys=True).encode()).hexdigest(),
        'slides': chosen, 'colours': draft, 'rules': rules,
        'bindings': {e['binding']:None for e in excs if 'binding' in e},
        'rasters': []}
    (out / "mapping_draft.json").write_text(json.dumps(mapping, ensure_ascii=False, indent=1), encoding="utf-8")

    cls_count = collections.Counter(c["class"] for c in colours.values())
    print(json.dumps({"uses": len(rows), "colours": len(colours), "by_class": cls_count,
                      "to_decide": sum(1 for v in draft.values() if v["to"] is None),
                      "pictures": len(pics), "media": len(media), "effects_on_shapes": len(effects),
                      "gradients": len(grads), "alpha_uses": sum(1 for r in rows if r["alpha"] is not None),
                      "free_text_alpha_exceptions": free, "out": str(out)}, ensure_ascii=False, indent=1))
    deck.close()


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main()
