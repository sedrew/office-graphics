#!/usr/bin/env python3
"""
compare.py — the Python half of compare.sh.

    python3 compare.py deck <out>   # deck.json → compare.pptx (one shape per slide)
    python3 compare.py pdf <out>    # results.json + pptx/ ours/ diff/ PNGs → compare.pdf

Each slide carries one `p:sp` whose `p:spPr` is exactly what compare.ts wrote
from `toDrawingML` (no `p:style`, so PowerPoint adds no theme line or fill).
"""
import json
import os
import sys

from lxml import etree


A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"


def deck(out):
    """Preset geometry through python-pptx's own API (`add_shape` + `adjustments`
    — the files `reference.py` builds open in PowerPoint with no repair), our
    xfrm / fill / ln / effectLst copied in; custGeom shapes take our `spPr`
    whole. Preflight: our avLst must name exactly python-pptx's guides of that
    preset with the same values — any mismatch stops before PowerPoint."""
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Emu

    mso = {}
    for m in MSO_SHAPE:
        mso.setdefault(m.xml_value, m)
    d = json.load(open(os.path.join(out, "deck.json")))
    k = d["emuPerPt"]
    prs = Presentation()
    prs.slide_width, prs.slide_height = Emu(d["slide"]["w"] * k), Emu(d["slide"]["h"] * k)
    errors = []
    for s in d["shapes"]:
        ours = etree.fromstring(s["spPr"])
        prst = ours.find(A + "prstGeom")
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        kind = mso.get(prst.get("prst")) if prst is not None else MSO_SHAPE.RECTANGLE
        if kind is None:
            errors.append(f"{s['name']}: no python-pptx preset {prst.get('prst')!r}")
            continue
        shp = slide.shapes.add_shape(kind, 0, 0, Emu(k), Emu(k))
        shp.name = s["name"]
        sp = shp._element
        if prst is None:  # custGeom: our spPr as is
            sp.replace(sp.spPr, ours)
        else:
            av = [(g.get("name"), int(g.get("fmla").split()[1])) for g in prst.iter(A + "gd")]
            names = [a.name for a in shp.adjustments._adjustments] if hasattr(shp.adjustments, "_adjustments") else None
            if av:
                if names is None or [n for n, _ in av] != names:
                    errors.append(f"{s['name']}: avLst {[n for n, _ in av]} != python-pptx {names}")
                    continue
                for i, (_, v) in enumerate(av):
                    shp.adjustments[i] = v / 100000
                got = [int(g.get("fmla").split()[1]) for g in sp.spPr.iter(A + "gd")]
                if any(abs(a - b) > 1 for a, b in zip(got, [v for _, v in av])):
                    errors.append(f"{s['name']}: python-pptx wrote {got}, ours {av}")
                    continue
            mine = sp.spPr
            for child in list(mine):
                if child.tag != A + "prstGeom":
                    mine.remove(child)
            for child in ours:
                if child.tag == A + "xfrm":
                    mine.insert(0, child)
                elif child.tag != A + "prstGeom":
                    mine.append(child)
        style = sp.find(P + "style")
        if style is not None:
            sp.remove(style)
    if errors:
        print(f"preflight FAILED — {len(errors)} shapes, PowerPoint not started:")
        for e in errors:
            print("  " + e)
        sys.exit(1)
    path = os.path.join(out, "compare.pptx")
    prs.save(path)
    print(f"wrote {path} — {len(d['shapes'])} slides, preflight ok")


def pdf(out):
    from PIL import Image, ImageDraw, ImageFont

    res = json.load(open(os.path.join(out, "results.json")))
    res.sort(key=lambda r: r["match"])
    F = "/System/Library/Fonts/Supplemental/Arial.ttf"
    FB = "/System/Library/Fonts/Supplemental/Arial Bold.ttf"
    font, small, bold, big = (ImageFont.truetype(F, 22), ImageFont.truetype(F, 18),
                              ImageFont.truetype(FB, 24), ImageFont.truetype(FB, 40))
    PW, PH, M = 1754, 2480, 70  # A4 @ 150 dpi
    ROWS, HEAD = 5, 120
    row_h = (PH - 2 * M - HEAD) // ROWS
    col_w = (PW - 2 * M) // 3
    img_h = row_h - 70

    def color(m):
        return (22, 128, 60) if m >= 99 else (190, 120, 0) if m >= 95 else (200, 30, 30)

    pages = []
    # summary
    p = Image.new("RGB", (PW, PH), "white")
    g = ImageDraw.Draw(p)
    at = lambda t: sum(r["match"] >= t for r in res)
    n = len(res)
    g.text((M, M), "PowerPoint vs наш рендер — фигуры", font=big, fill="black")
    y = M + 80
    for line in [
        "Слева: PowerPoint рисует p:spPr из toDrawingML (наш экспорт DrawingML).",
        "В центре: наш SVG (renderShapeSVG → resvg). Справа: попиксельная разница (pixelmatch).",
        "Совпадение % = 1 − отличающиеся пиксели / пиксели, закрашенные хотя бы на одной стороне.",
        "Порядок: от худшего совпадения к лучшему.",
        "",
        f"Фигур: {n}   ·   ≥ 99 %: {at(99)}   ·   ≥ 97 %: {at(97)}   ·   ≥ 90 %: {at(90)}   ·   < 90 %: {n - at(90)}",
        f"Из них корпус: {sum(not r['name'].startswith('adj/') for r in res)}, "
        f"нестандартные adj (adj/…): {sum(r['name'].startswith('adj/') for r in res)}",
    ]:
        g.text((M, y), line, font=font, fill="black")
        y += 36
    y += 20
    g.text((M, y), "Худшие 40", font=bold, fill="black")
    y += 44
    for r in res[:40]:
        g.text((M, y), f"{r['match']:5.1f} %", font=font, fill=color(r["match"]))
        g.text((M + 120, y), r["name"], font=font, fill="black")
        tail = r["geometry"] if len(r["geometry"]) < 48 else r["geometry"][:45] + "…"
        if r.get("note"):
            tail += "  — " + r["note"]
        g.text((M + 720, y), tail, font=small, fill=(90, 90, 90))
        y += 36
    pages.append(p)

    def fit(im):
        k = min(col_w / im.width, img_h / im.height, 1.0)
        return im.resize((max(1, int(im.width * k)), max(1, int(im.height * k))), Image.LANCZOS)

    for i in range(0, n, ROWS):
        p = Image.new("RGB", (PW, PH), "white")
        g = ImageDraw.Draw(p)
        for c, t in enumerate(["PowerPoint (наш DrawingML)", "Наш SVG", "Разница"]):
            g.text((M + c * col_w + 10, M + 40), t, font=bold, fill="black")
        g.line((M, M + HEAD - 20, PW - M, M + HEAD - 20), fill=(180, 180, 180), width=2)
        for j, r in enumerate(res[i:i + ROWS]):
            y0 = M + HEAD + j * row_h
            g.text((M + 10, y0), f"{r['match']:.1f} %", font=bold, fill=color(r["match"]))
            label = f"{r['name']}   [{r['geometry'][:70]}]" + (f"   — {r['note']}" if r.get("note") else "")
            g.text((M + 130, y0 + 2), label, font=small, fill="black")
            for c, sub in enumerate(("pptx", "ours", "diff")):
                im = fit(Image.open(os.path.join(out, sub, r["file"] + ".png")).convert("RGB"))
                x = M + c * col_w + (col_w - im.width) // 2
                p.paste(im, (x, y0 + 40))
                g.rectangle((x - 1, y0 + 39, x + im.width, y0 + 40 + im.height), outline=(220, 220, 220))
        g.text((PW - M - 120, PH - M + 20), f"{len(pages) + 1}", font=small, fill=(120, 120, 120))
        pages.append(p)

    path = os.path.join(out, "compare.pdf")
    # palette pages: Pillow writes RGB into a PDF as JPEG, and its JPEG codec is optional
    pages = [pg.convert("P", palette=Image.ADAPTIVE, colors=256) for pg in pages]
    pages[0].save(path, save_all=True, append_images=pages[1:], resolution=150)
    print(f"wrote {path} — {len(pages)} pages")


if __name__ == "__main__":
    {"deck": deck, "pdf": pdf}[sys.argv[1]](sys.argv[2])
