#!/usr/bin/env python3
"""
lines.py — PowerPoint references for `a:ln` (CT_LineProperties) + `a:pattFill`.

    python3 lines.py deck <out.pptx>     the probe deck + <out>.json (what is where)

Each slide isolates one property, drawn big so it can be measured off a
PowerPoint PDF export (`lines.sh`):
  1–2  prstDash — the 11 presets, 6 pt lines, flat / round caps
  3    cmpd (5) at 18 pt + algn in / ctr at 12 pt + miter limit 1 vs 8 + round / bevel joins
  4    headEnd / tailEnd — 6 types at med/med, triangle at 3 × 3 sizes, 1 / 8 pt lines
  5    a gradient line + a pattern line
  6–7  the 54 pattFill presets, black on white
The XML is written by hand (python-pptx has no API for most of it); every
value is from the ECMA-376 schema enumerations.
"""
import json, sys
from pptx import Presentation
from pptx.util import Pt
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from lxml import etree

A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
q = lambda t: '{%s}%s' % (A, t)

DASHES = ['solid', 'dot', 'dash', 'lgDash', 'dashDot', 'lgDashDot', 'lgDashDotDot', 'sysDash', 'sysDot', 'sysDashDot', 'sysDashDotDot']
CMPD = ['sng', 'dbl', 'thickThin', 'thinThick', 'tri']
ENDS = ['none', 'triangle', 'stealth', 'diamond', 'oval', 'arrow']
SIZES = ['sm', 'med', 'lg']
PATTERNS = ['pct5', 'pct10', 'pct20', 'pct25', 'pct30', 'pct40', 'pct50', 'pct60', 'pct70', 'pct75', 'pct80', 'pct90',
            'horz', 'vert', 'ltHorz', 'ltVert', 'dkHorz', 'dkVert', 'narHorz', 'narVert', 'dashHorz', 'dashVert', 'cross',
            'dnDiag', 'upDiag', 'ltDnDiag', 'ltUpDiag', 'dkDnDiag', 'dkUpDiag', 'wdDnDiag', 'wdUpDiag', 'dashDnDiag',
            'dashUpDiag', 'diagCross', 'smCheck', 'lgCheck', 'smGrid', 'lgGrid', 'dotGrid', 'smConfetti', 'lgConfetti',
            'horzBrick', 'diagBrick', 'solidDmnd', 'openDmnd', 'dotDmnd', 'plaid', 'sphere', 'weave', 'divot', 'shingle',
            'wave', 'trellis', 'zigZag']


def strip_style(shp):
    st = shp._element.find('{%s}style' % P)
    if st is not None:
        shp._element.remove(st)


def set_ln(shp, w_pt, **kw):
    """Replace the shape's a:ln with ours, children in schema order: fill, prstDash, join, headEnd, tailEnd."""
    spPr = shp._element.spPr
    for old in spPr.findall(q('ln')):
        spPr.remove(old)
    ln = etree.SubElement(spPr, q('ln'))
    ln.set('w', str(int(round(w_pt * 12700))))
    for k in ('cap', 'cmpd', 'algn'):
        if kw.get(k):
            ln.set(k, kw[k])
    if kw.get('fill') is not None:
        kw['fill'](ln)
    else:
        sf = etree.SubElement(ln, q('solidFill'))
        etree.SubElement(sf, q('srgbClr')).set('val', '000000')
    if kw.get('dash'):
        etree.SubElement(ln, q('prstDash')).set('val', kw['dash'])
    if kw.get('join') == 'miter':
        etree.SubElement(ln, q('miter')).set('lim', str(kw.get('lim', 800000)))
    elif kw.get('join') == 'round':
        etree.SubElement(ln, q('round'))
    elif kw.get('join') == 'bevel':
        etree.SubElement(ln, q('bevel'))
    for tag in ('headEnd', 'tailEnd'):
        e = kw.get(tag)
        if e:
            el = etree.SubElement(ln, q(tag))
            el.set('type', e[0])
            el.set('w', e[1])
            el.set('len', e[2])


def set_fill(shp, el):
    spPr = shp._element.spPr
    for t in ('solidFill', 'noFill', 'gradFill', 'pattFill'):
        for old in spPr.findall(q(t)):
            spPr.remove(old)
    spPr.find(q('prstGeom')).addnext(el)


def no_fill(shp):
    set_fill(shp, etree.Element(q('noFill')))


def white_fill(shp):
    sf = etree.Element(q('solidFill'))
    etree.SubElement(sf, q('srgbClr')).set('val', 'FFFFFF')
    set_fill(shp, sf)


def patt_el(prst):
    pf = etree.Element(q('pattFill'))
    pf.set('prst', prst)
    fg = etree.SubElement(pf, q('fgClr'))
    etree.SubElement(fg, q('srgbClr')).set('val', '000000')
    bg = etree.SubElement(pf, q('bgClr'))
    etree.SubElement(bg, q('srgbClr')).set('val', 'FFFFFF')
    return pf


def deck(out):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Pt(720), Pt(540)
    blank = prs.slide_layouts[6]
    meta = []

    def line(slide, x1, y1, x2, y2, w, name, **kw):
        c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Pt(x1), Pt(y1), Pt(x2), Pt(y2))
        strip_style(c)
        set_ln(c, w, **kw)
        meta.append({'slide': len(prs.slides), 'name': name, 'kind': 'line', 'x1': x1, 'y1': y1, 'x2': x2, 'y2': y2, 'w': w,
                     **{k: v for k, v in kw.items() if k != 'fill'}})

    # 1–2 dashes
    for cap in ('flat', 'rnd'):
        s = prs.slides.add_slide(blank)
        for i, d in enumerate(DASHES):
            line(s, 60, 40 + i * 44, 660, 40 + i * 44, 6, f'dash-{d}-{cap}', dash=d, cap=cap)

    # 3 compound / align / miter / joins
    s = prs.slides.add_slide(blank)
    for i, c in enumerate(CMPD):
        r = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(40 + i * 135), Pt(40), Pt(100), Pt(110))
        strip_style(r); no_fill(r); set_ln(r, 18, cmpd=c)
        meta.append({'slide': 3, 'name': f'cmpd-{c}', 'kind': 'rect', 'x': 40 + i * 135, 'y': 40, 'w': 100, 'h': 110, 'lw': 18, 'cmpd': c})
    for i, al in enumerate(('ctr', 'in')):
        r = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(60 + i * 200), Pt(220), Pt(140), Pt(100))
        strip_style(r); white_fill(r); set_ln(r, 12, algn=al)
        meta.append({'slide': 3, 'name': f'algn-{al}', 'kind': 'rect', 'x': 60 + i * 200, 'y': 220, 'w': 140, 'h': 100, 'lw': 12, 'algn': al})
    for i, lim in enumerate((100000, 800000)):
        r = s.shapes.add_shape(MSO_SHAPE.ISOSCELES_TRIANGLE, Pt(470 + i * 120), Pt(230), Pt(60), Pt(160))
        strip_style(r); no_fill(r); set_ln(r, 10, join='miter', lim=lim)
        meta.append({'slide': 3, 'name': f'miter-{lim}', 'kind': 'tri', 'x': 470 + i * 120, 'y': 230, 'w': 60, 'h': 160, 'lw': 10, 'lim': lim})
    for i, j in enumerate(('round', 'bevel')):
        r = s.shapes.add_shape(MSO_SHAPE.ISOSCELES_TRIANGLE, Pt(60 + i * 200), Pt(380), Pt(60), Pt(140))
        strip_style(r); no_fill(r); set_ln(r, 10, join=j)
        meta.append({'slide': 3, 'name': f'join-{j}', 'kind': 'tri', 'x': 60 + i * 200, 'y': 380, 'w': 60, 'h': 140, 'lw': 10, 'join': j})

    # 4 arrow ends
    s = prs.slides.add_slide(blank)
    for i, t in enumerate(ENDS):
        line(s, 60, 30 + i * 40, 300, 30 + i * 40, 3, f'end-{t}', tailEnd=(t, 'med', 'med'), headEnd=(t, 'med', 'med'))
    k = 0
    for w in SIZES:
        for ln_ in SIZES:
            line(s, 400, 30 + k * 40, 640, 30 + k * 40, 3, f'tri-{w}-{ln_}', tailEnd=('triangle', w, ln_))
            k += 1
    for i, lw in enumerate((1, 8)):
        line(s, 60, 300 + i * 70, 300, 300 + i * 70, lw, f'tri-med-med-w{lw}', tailEnd=('triangle', 'med', 'med'), headEnd=('arrow', 'med', 'med'))
    line(s, 400, 420, 520, 500, 4, 'end-diag', tailEnd=('stealth', 'lg', 'lg'))

    # 5 gradient / pattern line
    s = prs.slides.add_slide(blank)

    def grad(parent):
        gf = etree.SubElement(parent, q('gradFill'))
        lst = etree.SubElement(gf, q('gsLst'))
        for pos, col in ((0, 'FF0000'), (100000, '0000FF')):
            gs = etree.SubElement(lst, q('gs')); gs.set('pos', str(pos))
            etree.SubElement(gs, q('srgbClr')).set('val', col)
        etree.SubElement(gf, q('lin')).set('ang', '0')

    r = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(60), Pt(60), Pt(280), Pt(180))
    strip_style(r); no_fill(r); set_ln(r, 24, fill=grad)
    meta.append({'slide': 5, 'name': 'grad-line', 'kind': 'rect', 'x': 60, 'y': 60, 'w': 280, 'h': 180, 'lw': 24})
    r = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(400), Pt(60), Pt(280), Pt(180))
    strip_style(r); no_fill(r); set_ln(r, 24, fill=lambda p: p.append(patt_el('wdDnDiag')))
    meta.append({'slide': 5, 'name': 'patt-line', 'kind': 'rect', 'x': 400, 'y': 60, 'w': 280, 'h': 180, 'lw': 24})

    # a gradient FILL (not a line): how stops interpolate
    GRADS = (((0, 'FF0000'), (100000, '0000FF')), ((0, '000000'), (100000, 'FFFFFF')), ((0, 'FFC000'), (50000, '00B050'), (100000, '7030A0')),
             ((25000, '000000'), (75000, 'FFFFFF')), ((0, '000000'), (50000, '808080'), (100000, 'FFFFFF')), ((0, '000000'), (30000, '000000'), (100000, 'FFFFFF')))
    for k, stops in enumerate(GRADS):
        r = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(60 + (k % 3) * 220), Pt(290 + (k // 3) * 125), Pt(200), Pt(110))
        strip_style(r)
        gf = etree.Element(q('gradFill'))
        lst = etree.SubElement(gf, q('gsLst'))
        for pos, col in stops:
            gs = etree.SubElement(lst, q('gs')); gs.set('pos', str(pos))
            etree.SubElement(gs, q('srgbClr')).set('val', col)
        etree.SubElement(gf, q('lin')).set('ang', '0')
        set_fill(r, gf)
        ln = etree.SubElement(r._element.spPr, q('ln')); etree.SubElement(ln, q('noFill'))
        meta.append({'slide': 5, 'name': f'grad-fill-{k}', 'kind': 'gradfill', 'x': 60 + (k % 3) * 220, 'y': 290 + (k // 3) * 125, 'w': 200, 'h': 110, 'stops': [[p_ / 100000, c] for p_, c in stops]})

    # 6–7 patterns
    for page in range(2):
        s = prs.slides.add_slide(blank)
        for k, name in enumerate(PATTERNS[page * 27:(page + 1) * 27]):
            r_, c_ = divmod(k, 6)
            x, y = 30 + c_ * 115, 25 + r_ * 104
            r = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(x), Pt(y), Pt(100), Pt(80))
            strip_style(r)
            set_fill(r, patt_el(name))
            ln = etree.SubElement(r._element.spPr, q('ln')); etree.SubElement(ln, q('noFill'))
            meta.append({'slide': 6 + page, 'name': f'patt-{name}', 'kind': 'patt', 'x': x, 'y': y, 'w': 100, 'h': 80})

    prs.save(out)
    json.dump(meta, open(out.rsplit('.', 1)[0] + '.json', 'w'), indent=1)
    print(f'wrote {out}: {len(prs.slides)} slides, {len(meta)} items')


if __name__ == '__main__':
    {'deck': deck}[sys.argv[1]](*sys.argv[2:])
