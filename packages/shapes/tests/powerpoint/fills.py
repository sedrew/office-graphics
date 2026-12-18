#!/usr/bin/env python3
"""
fills.py — PowerPoint references for `EG_FillProperties` beyond solid / linear.

    python3 fills.py deck <out.pptx>     the probe deck + <out>.json (what is where)

  1  path gradients: circle / rect / shape, focus (fillToRect) centred and at a corner
  2  linear gradients: lin/@scaled 0 / 1, rotWithShape 0 / 1 on a turned shape,
     tileRect (left half) with flip none / x, a 3-stop circle
  3  blipFill: stretch, stretch + fillRect, srcRect crop, tile (default /
     50 % scale + centred + flip xy), the picture on a non-rect shape
  4  the 17 blip effects (CT_Blip children), one per stretched picture
The XML is written by hand; values are ECMA-376 schema enumerations.
"""
import json, os, sys
from pptx import Presentation
from pptx.util import Pt
from pptx.enum.shapes import MSO_SHAPE
from lxml import etree

A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
q = lambda t: '{%s}%s' % (A, t)
HERE = os.path.dirname(os.path.abspath(__file__))
PIC = os.path.join(HERE, 'assets', 'probe.png')


def strip_style(shp):
    st = shp._element.find('{%s}style' % P)
    if st is not None:
        shp._element.remove(st)


def set_fill(shp, el):
    spPr = shp._element.spPr
    for t in ('solidFill', 'noFill', 'gradFill', 'pattFill', 'blipFill'):
        for old in spPr.findall(q(t)):
            spPr.remove(old)
    spPr.find(q('prstGeom')).addnext(el)
    for old in spPr.findall(q('ln')):
        spPr.remove(old)
    ln = etree.SubElement(spPr, q('ln')); etree.SubElement(ln, q('noFill'))


def srgb(parent, val):
    etree.SubElement(parent, q('srgbClr')).set('val', val)


def grad(stops, path=None, ftr=None, lin=None, scaled=None, rot=None, flip=None, tile=None):
    gf = etree.Element(q('gradFill'))
    if flip:
        gf.set('flip', flip)
    if rot is not None:
        gf.set('rotWithShape', rot)
    lst = etree.SubElement(gf, q('gsLst'))
    for pos, col in stops:
        gs = etree.SubElement(lst, q('gs')); gs.set('pos', str(pos)); srgb(gs, col)
    if path:
        pe = etree.SubElement(gf, q('path')); pe.set('path', path)
        fr = etree.SubElement(pe, q('fillToRect'))
        for k, v in zip('ltrb', ftr or (50000, 50000, 50000, 50000)):
            fr.set(k, str(v))
    else:
        le = etree.SubElement(gf, q('lin')); le.set('ang', str(int((lin or 0) * 60000)))
        if scaled is not None:
            le.set('scaled', scaled)
    if tile:
        tr = etree.SubElement(gf, q('tileRect'))
        for k, v in zip('ltrb', tile):
            tr.set(k, str(v))
    return gf


def blip(rid, effects=(), src=None, stretch=None, tile=None):
    bf = etree.Element(q('blipFill')); bf.set('rotWithShape', '1')
    b = etree.SubElement(bf, q('blip')); b.set('{%s}embed' % R, rid)
    for e in effects:
        b.append(e)
    if src:
        s = etree.SubElement(bf, q('srcRect'))
        for k, v in zip('ltrb', src):
            s.set(k, str(v))
    if tile:
        t = etree.SubElement(bf, q('tile'))
        for k, v in tile.items():
            t.set(k, str(v))
    else:
        st = etree.SubElement(bf, q('stretch')); fr = etree.SubElement(st, q('fillRect'))
        for k, v in zip('ltrb', stretch or (0, 0, 0, 0)):
            if v:
                fr.set(k, str(v))
    return bf


def E(tag, attrs=None, kids=()):
    e = etree.Element(q(tag))
    for k, v in (attrs or {}).items():
        e.set(k, str(v))
    for kd in kids:
        e.append(kd)
    return e


def clr(val, alpha=None):
    c = E('srgbClr', {'val': val})
    if alpha is not None:
        c.append(E('alpha', {'val': alpha}))
    return c


EFFECTS = [
    ('alphaBiLevel', lambda: E('alphaBiLevel', {'thresh': 50000})),
    ('alphaCeiling', lambda: E('alphaCeiling')),
    ('alphaFloor', lambda: E('alphaFloor')),
    ('alphaInv', lambda: E('alphaInv', kids=[clr('7030A0')])),
    ('alphaMod', lambda: E('alphaMod', kids=[E('cont', kids=[E('alphaModFix', {'amt': 50000})])])),
    ('alphaModFix', lambda: E('alphaModFix', {'amt': 40000})),
    ('alphaRepl', lambda: E('alphaRepl', {'a': 50000})),
    ('biLevel', lambda: E('biLevel', {'thresh': 50000})),
    ('blur', lambda: E('blur', {'rad': 76200, 'grow': 0})),
    ('clrChange', lambda: E('clrChange', kids=[E('clrFrom', kids=[clr('DC2828')]), E('clrTo', kids=[clr('7030A0')])])),
    ('clrRepl', lambda: E('clrRepl', kids=[clr('7030A0')])),
    ('duotone', lambda: E('duotone', kids=[clr('000080'), clr('FFFF00')])),
    ('fillOverlay', lambda: E('fillOverlay', {'blend': 'mult'}, [E('solidFill', kids=[clr('00B0F0')])])),
    ('grayscl', lambda: E('grayscl')),
    ('hsl', lambda: E('hsl', {'hue': 5400000, 'sat': 0, 'lum': 0})),
    ('lum', lambda: E('lum', {'bright': 20000, 'contrast': 40000})),
    ('tint', lambda: E('tint', {'hue': 12000000, 'amt': 50000})),
    # the parameters one at a time (lum / hsl / blur)
    ('lum-bright20', lambda: E('lum', {'bright': 20000})),
    ('lum-contrast40', lambda: E('lum', {'contrast': 40000})),
    ('lum-bright-30', lambda: E('lum', {'bright': -30000})),
    ('lum-contrast-30', lambda: E('lum', {'contrast': -30000})),
    ('hsl-hue90', lambda: E('hsl', {'hue': 5400000, 'sat': 0, 'lum': 0})),
    ('hsl-h90-s100-l100', lambda: E('hsl', {'hue': 5400000, 'sat': 100000, 'lum': 100000})),
    ('hsl-sat50', lambda: E('hsl', {'hue': 0, 'sat': 50000, 'lum': 0})),
    ('hsl-sat-50', lambda: E('hsl', {'hue': 0, 'sat': -50000, 'lum': 0})),
    ('hsl-lum30', lambda: E('hsl', {'hue': 0, 'sat': 0, 'lum': 30000})),
    ('hsl-lum-30', lambda: E('hsl', {'hue': 0, 'sat': 0, 'lum': -30000})),
    ('blur-grow', lambda: E('blur', {'rad': 76200, 'grow': 1})),
    ('blur-small', lambda: E('blur', {'rad': 25400})),
]


def deck(out):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Pt(720), Pt(540)
    blank = prs.slide_layouts[6]
    meta = []

    def box(slide, shape, x, y, w, h, fill, name, **extra):
        r = slide.shapes.add_shape(shape, Pt(x), Pt(y), Pt(w), Pt(h))
        strip_style(r)
        if extra.get('rot'):
            r.rotation = extra['rot']
        set_fill(r, fill(slide) if callable(fill) else fill)
        meta.append({'slide': len(prs.slides), 'name': name, 'x': x, 'y': y, 'w': w, 'h': h, **extra})

    WB = ((0, 'FFFFFF'), (100000, '1F4E79'))
    s = prs.slides.add_slide(blank)
    tl = (0, 0, 100000, 100000)
    for i, (path, ftr, shape, nm) in enumerate([
        ('circle', None, MSO_SHAPE.RECTANGLE, 'circle-ctr'), ('rect', None, MSO_SHAPE.RECTANGLE, 'rect-ctr'),
        ('shape', None, MSO_SHAPE.STAR_5_POINT, 'shape-ctr-star'),
        ('circle', tl, MSO_SHAPE.RECTANGLE, 'circle-tl'), ('rect', tl, MSO_SHAPE.RECTANGLE, 'rect-tl'),
        ('shape', None, MSO_SHAPE.RECTANGLE, 'shape-ctr-rect'),
        ('circle', (20000, 30000, 40000, 50000), MSO_SHAPE.RECTANGLE, 'circle-rect-focus'),
        ('rect', (20000, 30000, 40000, 50000), MSO_SHAPE.RECTANGLE, 'rect-rect-focus'),
        ('shape', None, MSO_SHAPE.OVAL, 'shape-ctr-oval')]):
        x, y = 30 + (i % 3) * 230, 30 + (i // 3) * 170
        box(s, shape, x, y, 200, 140, grad(WB, path, ftr), nm, path=path, ftr=ftr)

    s = prs.slides.add_slide(blank)
    RB = ((0, 'FF0000'), (100000, '0000FF'))
    RYB = ((0, 'FF0000'), (50000, 'FFFF00'), (100000, '0000FF'))
    box(s, MSO_SHAPE.RECTANGLE, 30, 30, 320, 100, grad(RYB, lin=45, scaled='0'), 'lin45-scaled0', ang=45, scaled=0)
    box(s, MSO_SHAPE.RECTANGLE, 370, 30, 320, 100, grad(RYB, lin=45, scaled='1'), 'lin45-scaled1', ang=45, scaled=1)
    box(s, MSO_SHAPE.RECTANGLE, 60, 190, 240, 100, grad(RYB, lin=0, rot='0'), 'rot30-rws0', rot=30, rws=0)
    box(s, MSO_SHAPE.RECTANGLE, 400, 190, 240, 100, grad(RYB, lin=0, rot='1'), 'rot30-rws1', rot=30, rws=1)
    box(s, MSO_SHAPE.RECTANGLE, 30, 360, 200, 100, grad(RB, lin=0, tile=(0, 0, 50000, 0)), 'tile-left', tile=(0, 0, 50000, 0))
    box(s, MSO_SHAPE.RECTANGLE, 260, 360, 200, 100, grad(RB, lin=0, tile=(0, 0, 50000, 0), flip='x'), 'tile-left-flipx', tile=(0, 0, 50000, 0), flip='x')
    box(s, MSO_SHAPE.RECTANGLE, 490, 360, 200, 100, grad(RYB, path='circle'), 'circle-3stop')

    s = prs.slides.add_slide(blank)
    _, rid = s.part.get_or_add_image_part(PIC)
    for i, (nm, kw) in enumerate([
        ('stretch', {}), ('stretch-fillRect', {'stretch': (10000, 20000, 30000, 0)}),
        ('srcRect', {'src': (25000, 0, 25000, 50000)}),
        ('tile-default', {'tile': {'tx': 0, 'ty': 0, 'sx': 100000, 'sy': 100000, 'algn': 'tl'}}),
        ('tile-50-ctr-xy', {'tile': {'tx': 0, 'ty': 0, 'sx': 50000, 'sy': 50000, 'flip': 'xy', 'algn': 'ctr'}}),
        ('tile-offset', {'tile': {'tx': 127000, 'ty': 254000, 'sx': 75000, 'sy': 75000, 'algn': 'tl'}})]):
        x, y = 30 + (i % 3) * 230, 30 + (i // 3) * 200
        box(s, MSO_SHAPE.RECTANGLE, x, y, 200, 160, blip(rid, **kw), nm, **{k: v for k, v in kw.items()})
    box(s, MSO_SHAPE.OVAL, 30, 420, 200, 100, blip(rid), 'stretch-oval')
    # the same picture with a DPI in the file: what a 100 % tile is
    for j, dpi in enumerate((72, 96)):
        _, rj = s.part.get_or_add_image_part(os.path.join(HERE, 'assets', f'probe-{dpi}dpi.png'))
        box(s, MSO_SHAPE.RECTANGLE, 260 + j * 230, 420, 200, 110, blip(rj, tile={'tx': 0, 'ty': 0, 'sx': 100000, 'sy': 100000, 'algn': 'tl'}), f'tile-dpi{dpi}', tile={'sx': 100000}, dpi=dpi)

    s = prs.slides.add_slide(blank)
    _, rid = s.part.get_or_add_image_part(PIC)
    for i, (nm, mk) in enumerate(EFFECTS):
        x, y = 20 + (i % 6) * 117, 20 + (i // 6) * 100
        box(s, MSO_SHAPE.RECTANGLE, x, y, 104, 78, blip(rid, effects=[mk()]), 'fx-' + nm)

    prs.save(out)
    json.dump(meta, open(out.rsplit('.', 1)[0] + '.json', 'w'), indent=1)
    print(f'wrote {out}: {len(prs.slides)} slides, {len(meta)} items')


if __name__ == '__main__':
    {'deck': deck}[sys.argv[1]](*sys.argv[2:])
