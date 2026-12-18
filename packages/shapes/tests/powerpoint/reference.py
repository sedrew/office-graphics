#!/usr/bin/env python3
"""
reference.py — the PowerPoint side of the shapes golden corpus.

    python3 reference.py deck            # cases → _deck.pptm (+ the DumpShapes VBA module)
    python3 reference.py import <dir>    # DumpShapes output → cases/<g>/<c>/reference.json

`run.sh` chains both around PowerPoint (macOS). By hand (any OS): `deck`, open
`_deck.pptm` in PowerPoint, run the `DumpShapes` macro, then `import` the folder
it wrote `shapes-dump.tsv` + `shapes-freeform.pptm` into.

Deck: one auto-shape per case whose `spec.preset` + `spec.adj` map 1:1 onto a
PowerPoint preset, 4x3 per slide, named after the case id. Only geometry
matters — fill / stroke / effects / rotation stay ours (the test re-renders the
reference outline with the case's own spec).

reference.json — PowerPoint's own outline of the preset, as `ShapeSpec.custom`
paths in the nominal box (pt, deck scale) + the effective adjustments:

    { "app": "16.93", "type": 5, "adj": [0.16667],
      "paths": [{ "w": 144, "h": 108, "d": "M0 18 C…Z", "fill"?: "none", "stroke"?: false }] }
"""
import json
import os
import re
import sys
import zipfile

from lxml import etree

HERE = os.path.dirname(os.path.abspath(__file__))
CASES = os.path.join(HERE, "..", "cases")
DECK = os.path.join(HERE, "_deck.pptm")
BAS = os.path.join(HERE, "DumpShapes.bas")

SLIDE_W, SLIDE_H = 13.333, 7.5  # in
COLS, ROWS = 4, 3
PAD = 0.35  # in, inside each cell
EMU_PER_PT = 12700

# our preset → DrawingML prst, where the names differ
ALIAS = {"arc2": "arc", "cube2": "cube", "snipRect": "octagon"}
# our default adj where it differs from the aliased preset's
ALIAS_ADJ = {"snipRect": [0.16667]}

# How each `spec.adj[i]` maps onto PowerPoint's adjustment i (python-pptx
# units: DrawingML guide / 100000). A preset not listed takes no adj — its
# meaning differs from PowerPoint's, so a case may use it only at default.
#   frac    the guide fraction itself
#   ang     degrees, 0 = 12 o'clock, cw → DrawingML 60000ths from 3 o'clock
#   half    star inner/outer radius ratio; the guide stores half of it
#   hole    donut hole radius / outer radius → ring thickness (1 - v) / 2
#   minus1  teardrop tip 1 (round) … 2 (corner) → guide 0 … 1
_F = ("frac",)
KINDS = {
    **{p: _F for p in (
        "roundRect round1Rect triangle parallelogram trapezoid hexagon homePlate chevron plus octagon plaque "
        "snip1Rect frame diagStripe cube bevel moon mathPlus mathMinus quadArrow leftBracket rightBracket "
        "bracketPair bracePair noSmoking snipRect cube2").split()},
    **{p: _F * 2 for p in (
        "round2SameRect round2DiagRect snip2DiagRect snipRoundRect rightArrow leftArrow upArrow downArrow "
        "halfFrame corner mathEqual leftRightArrow upDownArrow stripedRightArrow notchedRightArrow "
        "nonIsoscelesTrapezoid snip2SameRect leftBrace rightBrace wedgeRectCallout wedgeEllipseCallout").split()},
    **{"star%d" % n: ("half",) for n in (4, 5, 6, 7, 8, 10, 12, 16, 24, 32)},
    "pie": ("ang", "ang"), "chord": ("ang", "ang"), "arc2": ("ang", "ang"),
    "blockArc": ("ang", "ang", "frac"),
    "donut": ("hole",),
    "teardrop": ("minus1",),
    "wedgeRoundRectCallout": _F * 3,
}

# cornerStyle profiles PowerPoint has no preset for
NO_PRESET_CORNERS = ("smooth", "squircle", "scoop", "sharp", "snip")


def to_pptx_adj(kind, v):
    v = float(v)
    if kind == "ang":
        return ((v - 90.0) % 360.0) * 0.6
    if kind == "half":
        return v / 2.0
    if kind == "hole":
        return (1.0 - v) / 2.0
    if kind == "minus1":
        return v - 1.0
    return v


def discover():
    """'group/name' ids of cases/<group>/<name>/input.json."""
    out = []
    for g in sorted(os.listdir(CASES)):
        gp = os.path.join(CASES, g)
        if g.startswith("_") or not os.path.isdir(gp):
            continue
        out += [f"{g}/{c}" for c in sorted(os.listdir(gp)) if os.path.isfile(os.path.join(gp, c, "input.json"))]
    return out


def unmappable(spec, mso):
    """None if the spec's geometry is a PowerPoint preset, else why not."""
    preset = spec["preset"]
    if ALIAS.get(preset, preset) not in mso:
        return "no PowerPoint preset %r" % preset
    if spec.get("custom"):
        return "custom geometry"
    if spec.get("cornerStyle") in NO_PRESET_CORNERS:
        return "cornerStyle %r" % spec["cornerStyle"]
    if len(spec.get("adj") or []) > len(KINDS.get(preset, ())):
        return "adj of %r has no PowerPoint equivalent" % preset
    return None


# ── deck ────────────────────────────────────────────────────────────────


def build_deck():
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Inches
    from pyopenvba import PowerPointFile

    mso = {}
    for m in MSO_SHAPE:
        mso.setdefault(m.xml_value, m)

    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(SLIDE_W), Inches(SLIDE_H)
    cell_w, cell_h = SLIDE_W / COLS, SLIDE_H / ROWS
    placed, skipped, slide = 0, [], None
    for name in discover():
        spec = json.load(open(os.path.join(CASES, name, "input.json")))["spec"]
        why = unmappable(spec, mso)
        if why:
            skipped.append((name, why))
            continue
        if placed % (COLS * ROWS) == 0:
            slide = prs.slides.add_slide(prs.slide_layouts[6])
        col, row = placed % COLS, (placed // COLS) % ROWS
        placed += 1
        # nominal box scaled to fit its cell (preset geometry scales uniformly)
        k = min((cell_w - 2 * PAD) * 72 / spec["w"], (cell_h - 2 * PAD) * 72 / spec["h"], 1.0)
        w, h = spec["w"] * k / 72, spec["h"] * k / 72
        x, y = col * cell_w + (cell_w - w) / 2, row * cell_h + (cell_h - h) / 2
        preset = spec["preset"]
        shp = slide.shapes.add_shape(mso[ALIAS.get(preset, preset)], Inches(x), Inches(y), Inches(w), Inches(h))
        shp.name = name
        adj = spec.get("adj") or ALIAS_ADJ.get(preset, [])
        for i, (kind, v) in enumerate(zip(KINDS.get(preset, ()), adj)):
            if v is not None:
                shp.adjustments[i] = to_pptx_adj(kind, v)

    # .pptx → macro-enabled .pptm carrying DumpShapes.bas
    tmp = DECK + ".tmp"
    prs.save(tmp)
    ct_pptx = b"application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
    ct_pptm = b"application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml"
    with zipfile.ZipFile(tmp) as zi, zipfile.ZipFile(DECK, "w", zipfile.ZIP_DEFLATED) as zo:
        for it in zi.infolist():
            data = zi.read(it.filename)
            zo.writestr(it, data.replace(ct_pptx, ct_pptm) if it.filename == "[Content_Types].xml" else data)
    os.remove(tmp)
    with PowerPointFile(DECK) as p:
        code = open(BAS, encoding="utf-8").read().split("\n", 1)[1]  # drop the Attribute line
        p.add_vba_project().add_module("DumpShapes", code)
        p.save(DECK)

    print(f"wrote {os.path.relpath(DECK)} — {placed} shapes on {len(prs.slides)} slides, {len(skipped)} skipped")
    for n, why in skipped:
        print(f"  skip {n}: {why}")


# ── import ──────────────────────────────────────────────────────────────

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
}
NPTS = {"moveTo": 1, "lnTo": 1, "quadBezTo": 2, "cubicBezTo": 3}
SVG = {"moveTo": "M", "lnTo": "L", "quadBezTo": "Q", "cubicBezTo": "C"}


def read_dump(path):
    """shapes-dump.tsv → (meta, {case: {key: value}})."""
    meta, shapes = {}, {}
    for line in open(path, encoding="utf-8", errors="replace"):
        parts = line.rstrip("\r\n").split("\t")
        if len(parts) != 3:
            continue
        name, key, v = parts
        (shapes.setdefault(name, {}) if name else meta)[key] = v
    return meta, shapes


def shapes_of(path):
    """A deck → {case: (off, ext, custGeom paths | None)}, EMU; paths = [(w, h, fill, stroke, [(cmd, [(x, y)…])…])…]."""
    out = {}
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if not re.match(r"ppt/slides/slide\d+\.xml$", n):
                continue
            root = etree.fromstring(z.read(n))
            for sp in root.iter("{%s}sp" % NS["p"]):
                name = sp.find("p:nvSpPr/p:cNvPr", NS).get("name")
                geom = sp.find("p:spPr/a:custGeom", NS)
                xfrm = sp.find("p:spPr/a:xfrm", NS)
                if xfrm is None:
                    continue
                off = xfrm.find("a:off", NS)
                ext = xfrm.find("a:ext", NS)
                paths = None if geom is None else []
                for p in [] if geom is None else geom.findall("a:pathLst/a:path", NS):
                    cmds = []
                    for c in p:
                        op = etree.QName(c).localname
                        if op == "close":
                            cmds.append(("close", []))
                        elif op in NPTS:
                            cmds.append((op, [(float(pt.get("x")), float(pt.get("y"))) for pt in c.findall("a:pt", NS)]))
                        else:
                            raise SystemExit(f"{name}: unsupported custGeom command {op}")
                    paths.append((float(p.get("w")), float(p.get("h")), p.get("fill", "norm"),
                                  p.get("stroke", "1") not in ("0", "false"), cmds))
                out[name] = ((float(off.get("x")), float(off.get("y"))),
                             (float(ext.get("cx")), float(ext.get("cy"))), paths)
    return out


def num(v):
    s = ("%.3f" % v).rstrip("0").rstrip(".")
    return "0" if s == "-0" else s


def import_dump(src):
    meta, shapes = read_dump(os.path.join(src, "shapes-dump.tsv"))
    if meta.get("done") != "1":
        raise SystemExit("shapes-dump.tsv is incomplete — did DumpShapes finish?")
    deck = shapes_of(DECK)
    ffs = shapes_of(os.path.join(src, "shapes-freeform.pptm"))
    written, failed = 0, []
    for name in discover():
        out = os.path.join(CASES, name, "reference.json")
        d = shapes.get(name)
        if d is None:
            if os.path.exists(out):
                os.remove(out)  # no longer on the deck
            continue
        if "error" in d or ffs.get(name, (0, 0, None))[2] is None:
            failed.append((name, d.get("error", "not converted to a freeform")))
            continue
        # the freeform's box can differ from the auto-shape's (callout leaders,
        # arcs): express every path in the nominal box the deck placed, pt
        (bx, by), (bw, bh), _ = deck[name]
        left, top, w, h = bx / EMU_PER_PT, by / EMU_PER_PT, bw / EMU_PER_PT, bh / EMU_PER_PT
        (ox, oy), (cx, cy), paths = ffs[name]
        ref_paths = []
        for pw, ph, fill, stroke, cmds in paths:
            def xy(p):
                return num((ox + p[0] * cx / pw) / EMU_PER_PT - left), num((oy + p[1] * cy / ph) / EMU_PER_PT - top)
            segs = []
            for op, pts in cmds:
                segs.append("Z" if op == "close" else SVG[op] + " ".join("%s %s" % xy(p) for p in pts))
            entry = {"w": round(w, 3), "h": round(h, 3), "d": " ".join(segs)}
            if fill != "norm":
                entry["fill"] = fill
            if not stroke:
                entry["stroke"] = False
            ref_paths.append(entry)
        n_adj = int(d.get("adj.count", "0"))
        ref = {
            "app": meta.get("app.version", ""),
            "type": int(float(d["type"])),
            "adj": [round(float(d["adj%d" % i]), 5) for i in range(1, n_adj + 1)],
            "paths": ref_paths,
        }
        with open(out, "w", encoding="utf-8") as fh:
            json.dump(ref, fh, indent=1)
            fh.write("\n")
        written += 1
    print(f"reference.json: {written} written, {len(failed)} failed (PowerPoint {meta.get('app.version')})")
    for n, why in failed:
        print(f"  ! {n}: {why}")


if __name__ == "__main__":
    cmd = sys.argv[1] if len(sys.argv) > 1 else ""
    if cmd == "deck":
        build_deck()
    elif cmd == "import" and len(sys.argv) > 2:
        import_dump(sys.argv[2])
    else:
        raise SystemExit(__doc__)
