#!/usr/bin/env python3
"""
effects.py — PowerPoint references for `a:effectLst` (and `a:effectDag`).

    python3 effects.py deck <out.pptx>     the probe deck + <out>.json (what is where)

  1  outerShdw: hard offset, sx / sy / kx / ky about algn, a perspective
     shadow, rotWithShape 0 / 1 on a turned shape, blur
  2  softEdge, blur (grow 1 / 0), reflection (tight / offset / full / custom
     stops), reflection rotWithShape 0 / 1, softEdge on a star
  3  prstShdw shdw1..shdw20, dist 0
  4  prstShdw shdw1..shdw20, dist 10 pt at 45°
  5  fillOverlay (over / mult / screen / darken / lighten, a gradient overlay),
     effectDag sib / tree
  6  combinations: shadow + glow + softEdge + reflection, innerShdw + softEdge,
     blur + shadow, glow + reflection
The XML is written by hand; values are ECMA-376 schema enumerations.
"""
import json, sys
from pptx import Presentation
from pptx.util import Pt
from pptx.enum.shapes import MSO_SHAPE
from lxml import etree

A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
EMU = 12700


def frag(xml):
    return etree.fromstring(f'<root xmlns:a="{A}">{xml}</root>')


def shadow_xml(**k):
    """outerShdw attributes in pt / degrees / fractions → XML."""
    a = []
    for key, scale in (('blurRad', EMU), ('dist', EMU), ('dir', 60000), ('sx', 100000), ('sy', 100000), ('kx', 60000), ('ky', 60000)):
        if key in k:
            a.append(f'{key}="{int(round(k[key] * scale))}"')
    for key in ('algn', 'rotWithShape'):
        if key in k:
            a.append(f'{key}="{k[key]}"')
    return f'<a:outerShdw {" ".join(a)}>{clr(k.get("color", "000000"), k.get("alpha"))}</a:outerShdw>'


def clr(val, alpha=None):
    return f'<a:srgbClr val="{val}">' + (f'<a:alpha val="{int(alpha * 100000)}"/>' if alpha is not None else '') + '</a:srgbClr>'


def refl(**k):
    a = []
    for key, scale in (('blurRad', EMU), ('dist', EMU), ('dir', 60000), ('fadeDir', 60000), ('stA', 100000), ('stPos', 100000),
                       ('endA', 100000), ('endPos', 100000), ('sx', 100000), ('sy', 100000), ('kx', 60000), ('ky', 60000)):
        if key in k:
            a.append(f'{key}="{int(round(k[key] * scale))}"')
    for key in ('algn', 'rotWithShape'):
        if key in k:
            a.append(f'{key}="{k[key]}"')
    return f'<a:reflection {" ".join(a)}/>'


FILL = '<a:solidFill><a:srgbClr val="4472C4"/></a:solidFill>'
GRAD = ('<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FFFFFF"/></a:gs><a:gs pos="100000"><a:srgbClr val="1F4E79"/></a:gs></a:gsLst>'
        '<a:lin ang="0" scaled="1"/></a:gradFill>')


def deck(out):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Pt(720), Pt(540)
    blank = prs.slide_layouts[6]
    meta = []

    def put(slide, shape, x, y, w, h, effects, name, fill=FILL, rot=0, **extra):
        r = slide.shapes.add_shape(shape, Pt(x), Pt(y), Pt(w), Pt(h))
        st = r._element.find('{%s}style' % P)
        if st is not None:
            r._element.remove(st)
        if rot:
            r.rotation = rot
        spPr = r._element.spPr
        geom = spPr.find('{%s}prstGeom' % A)
        for el in reversed(list(frag(fill + '<a:ln><a:noFill/></a:ln>' + effects))):
            geom.addnext(el)
        meta.append({'slide': len(prs.slides), 'name': name, 'x': x, 'y': y, 'w': w, 'h': h, 'rot': rot, 'effects': effects, 'fill': fill, **extra})

    def grid(cases, cols=4, cw=180, ch=180, w=100, h=70):
        s = prs.slides.add_slide(blank)
        for i, c in enumerate(cases):
            name, eff = c[0], c[1]
            kw = c[2] if len(c) > 2 else {}
            x = (i % cols) * cw + (cw - w) / 2
            y = (i // cols) * ch + (ch - h) / 2
            put(s, kw.pop('shape', MSO_SHAPE.RECTANGLE), x, y, w, h, eff, name, **kw)

    L = lambda xml: f'<a:effectLst>{xml}</a:effectLst>'
    grid([
        ('shdw-hard', L(shadow_xml(dist=10, dir=45))),
        ('shdw-sxsy50-ctr', L(shadow_xml(sx=0.5, sy=0.5, algn='ctr', color='C00000'))),
        ('shdw-sy50-b', L(shadow_xml(sy=0.5, algn='b', color='C00000'))),
        ('shdw-sy-50-b', L(shadow_xml(sy=-0.5, algn='b', color='C00000'))),
        ('shdw-kx30-sy-50-b', L(shadow_xml(kx=30, sy=-0.5, algn='b', color='C00000'))),
        ('shdw-ky20-l', L(shadow_xml(ky=20, algn='l', color='C00000'))),
        ('shdw-sx150-tl', L(shadow_xml(sx=1.5, algn='tl', color='C00000', alpha=0.5))),
        ('shdw-persp-ul', L(shadow_xml(sx=1, sy=0.23, kx=20, algn='br', dist=1, dir=135, color='C00000'))),
        ('shdw-rot-rws0', L(shadow_xml(dist=15, dir=0, rotWithShape=0)), {'rot': 30}),
        ('shdw-rot-rws1', L(shadow_xml(dist=15, dir=0, rotWithShape=1)), {'rot': 30}),
        ('shdw-blur10', L(shadow_xml(blurRad=10, dist=0, color='C00000'))),
        ('shdw-sy50-b-blur8', L(shadow_xml(sy=0.5, algn='b', blurRad=8, color='C00000'))),
    ])
    grid([
        ('soft5', L('<a:softEdge rad="63500"/>')),
        ('soft12', L('<a:softEdge rad="152400"/>')),
        ('blur5-grow', L('<a:blur rad="63500" grow="1"/>')),
        ('blur5-nogrow', L('<a:blur rad="63500" grow="0"/>')),
        ('blur12-grow', L('<a:blur rad="152400"/>')),
        ('refl-tight', L(refl(blurRad=0.5, stA=0.52, endA=0.003, endPos=0.35, dir=90, sy=-1, algn='bl', rotWithShape=0))),
        ('refl-half-4pt', L(refl(blurRad=0.5, stA=0.5, endA=0.003, endPos=0.55, dist=4, dir=90, sy=-1, algn='bl', rotWithShape=0))),
        ('refl-full', L(refl(stA=1, endA=0, endPos=1, dir=90, sy=-1, algn='bl'))),
        ('refl-custom', L(refl(stA=0.8, stPos=0.2, endA=0.2, endPos=0.8, dist=8, dir=90, sy=-1, algn='bl'))),
        ('refl-rot-rws0', L(refl(stA=1, endA=0, endPos=1, dir=90, sy=-1, algn='bl', rotWithShape=0)), {'rot': 20}),
        ('refl-rot-rws1', L(refl(stA=1, endA=0, endPos=1, dir=90, sy=-1, algn='bl', rotWithShape=1)), {'rot': 20}),
        ('soft8-star', L('<a:softEdge rad="101600"/>'), {'shape': MSO_SHAPE.STAR_5_POINT}),
    ])
    for dist in (0, 10):
        grid([(f'prst-shdw{k}-d{dist}', L(f'<a:prstShdw prst="shdw{k}" dist="{dist * EMU}" dir="2700000">{clr("000000", 0.6)}</a:prstShdw>'))
              for k in range(1, 21)], cols=5, cw=144, ch=135, w=80, h=55)
    OV = lambda blend, fill='<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>': L(f'<a:fillOverlay blend="{blend}">{fill}</a:fillOverlay>')
    grid([
        ('ov-over', OV('over'), {'fill': GRAD}),
        ('ov-mult', OV('mult'), {'fill': GRAD}),
        ('ov-screen', OV('screen'), {'fill': GRAD}),
        ('ov-darken', OV('darken'), {'fill': GRAD}),
        ('ov-lighten', OV('lighten'), {'fill': GRAD}),
        ('ov-over-alpha', OV('over', '<a:solidFill><a:srgbClr val="FF0000"><a:alpha val="50000"/></a:srgbClr></a:solidFill>'), {'fill': GRAD}),
        ('ov-mult-grad', OV('mult', '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FFFF00"/></a:gs><a:gs pos="100000"><a:srgbClr val="FF0000"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="1"/></a:gradFill>'), {'fill': GRAD}),
        ('dag-sib', '<a:effectDag type="sib">' + shadow_xml(dist=10, dir=45) + '<a:glow rad="101600">' + clr('FFC000', 0.6) + '</a:glow></a:effectDag>'),
        ('dag-tree', '<a:effectDag type="tree">' + '<a:glow rad="101600">' + clr('FFC000', 0.6) + '</a:glow>' + shadow_xml(dist=10, dir=45) + '</a:effectDag>'),
    ])
    grid([
        ('combo-all', L('<a:glow rad="76200">' + clr('FFC000', 0.6) + '</a:glow>' + shadow_xml(blurRad=4, dist=6, dir=45, alpha=0.6)
                        + refl(stA=0.5, endA=0, endPos=0.5, dist=2, dir=90, sy=-1, algn='bl') + '<a:softEdge rad="38100"/>')),
        ('combo-inner-soft', L('<a:innerShdw blurRad="63500" dist="50800" dir="2700000">' + clr('000000', 0.7) + '</a:innerShdw><a:softEdge rad="38100"/>')),
        ('combo-blur-shdw', L('<a:blur rad="38100" grow="1"/>' + shadow_xml(dist=10, dir=45))),
        ('combo-glow-refl', L('<a:glow rad="76200">' + clr('FFC000', 0.6) + '</a:glow>' + refl(stA=1, endA=0, endPos=1, dir=90, sy=-1, algn='bl'))),
    ])
    prs.save(out)
    json.dump(meta, open(out.rsplit('.', 1)[0] + '.json', 'w'), indent=1)
    print(f'wrote {out}: {len(prs.slides)} slides, {len(meta)} items')


def deck2(out):
    """prstShdw geometry (an outline shape: the shadow's corners are all visible) + blur radii."""
    prs = Presentation()
    prs.slide_width, prs.slide_height = Pt(720), Pt(540)
    meta = []
    OUTLINE = '<a:noFill/>'

    def slide(cases, cols=5, cw=144, ch=135, w=80, h=55, fill=FILL, line='<a:ln><a:noFill/></a:ln>'):
        s = prs.slides.add_slide(prs.slide_layouts[6])
        for i, (name, eff) in enumerate(cases):
            x = (i % cols) * cw + (cw - w) / 2
            y = (i // cols) * ch + (ch - h) / 2
            r = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(x), Pt(y), Pt(w), Pt(h))
            st = r._element.find('{%s}style' % P)
            if st is not None:
                r._element.remove(st)
            geom = r._element.spPr.find('{%s}prstGeom' % A)
            for el in reversed(list(frag(fill + line + eff))):
                geom.addnext(el)
            meta.append({'slide': len(prs.slides), 'name': name, 'x': x, 'y': y, 'w': w, 'h': h, 'effects': eff})

    L = lambda xml: f'<a:effectLst>{xml}</a:effectLst>'
    LINE = '<a:ln w="25400"><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></a:ln>'
    for dist in (0, 10):
        slide([(f'prst-shdw{k}-d{dist}', L(f'<a:prstShdw prst="shdw{k}" dist="{dist * EMU}" dir="2700000">{clr("FF0000")}</a:prstShdw>'))
               for k in range(1, 21)], fill=OUTLINE, line=LINE)
    slide([
        ('soft2', L('<a:softEdge rad="25400"/>')),
        ('soft8', L('<a:softEdge rad="101600"/>')),
        ('soft20', L('<a:softEdge rad="254000"/>')),
        ('shdw-blur4', L(shadow_xml(blurRad=4, color='C00000'))),
        ('shdw-blur20', L(shadow_xml(blurRad=20, color='C00000'))),
        ('inner-blur10', L('<a:innerShdw blurRad="127000">' + clr('C00000') + '</a:innerShdw>')),
        ('glow12', L('<a:glow rad="152400">' + clr('C00000') + '</a:glow>')),
        ('blur12-nogrow', L('<a:blur rad="152400" grow="0"/>')),
        ('refl-blur6', L(refl(blurRad=6, stA=1, endA=1, endPos=1, dist=10, dir=90, sy=-1, algn='bl'))),
        ('refl-sy50-fade0', L(refl(stA=1, endA=0, endPos=1, fadeDir=0, sy=-0.5, dir=90, algn='bl'))),
    ], cols=4, cw=180, ch=180, w=100, h=70)
    prs.save(out)
    json.dump(meta, open(out.rsplit('.', 1)[0] + '.json', 'w'), indent=1)
    print(f'wrote {out}: {len(prs.slides)} slides, {len(meta)} items')


def deck3(out):
    """Shadows on an ellipse / circle: the silhouette is curved and the box
    corners are empty, so `algn` anchoring, a turned shape's frame and the
    inner shadow's edge show what a rectangle hides. Rectangle twins of the
    turned + scaled cases tell the frame apart."""
    prs = Presentation()
    prs.slide_width, prs.slide_height = Pt(720), Pt(540)
    meta = []
    E, C, R = MSO_SHAPE.OVAL, MSO_SHAPE.OVAL, MSO_SHAPE.RECTANGLE
    LINE = '<a:ln w="25400"><a:solidFill><a:srgbClr val="1F3864"/></a:solidFill></a:ln>'

    def slide(cases, cols=4, cw=180, ch=180):
        s = prs.slides.add_slide(prs.slide_layouts[6])
        for i, c in enumerate(cases):
            name, kind, eff = c[0], c[1], c[2]
            kw = c[3] if len(c) > 3 else {}
            w, h = (80, 80) if name.startswith('circ') else (100, 70)
            x = (i % cols) * cw + (cw - w) / 2
            y = (i // cols) * ch + (ch - h) / 2
            r = s.shapes.add_shape(kind, Pt(x), Pt(y), Pt(w), Pt(h))
            st = r._element.find('{%s}style' % P)
            if st is not None:
                r._element.remove(st)
            rot = kw.get('rot', 0)
            if rot:
                r.rotation = rot
            line = kw.get('line', '<a:ln><a:noFill/></a:ln>')
            geom = r._element.spPr.find('{%s}prstGeom' % A)
            for el in reversed(list(frag(FILL + line + eff))):
                geom.addnext(el)
            meta.append({'slide': len(prs.slides), 'name': name, 'preset': 'rect' if kind == R else 'ellipse', 'x': x, 'y': y, 'w': w, 'h': h,
                         'rot': rot, 'effects': eff, 'fill': FILL, **({'line': 2} if 'line' in kw else {})})

    L = lambda xml: f'<a:effectLst>{xml}</a:effectLst>'
    INNER = lambda **k: (f'<a:innerShdw blurRad="{int(k.get("blurRad", 0) * EMU)}" dist="{int(k.get("dist", 0) * EMU)}" dir="{int(k.get("dir", 0) * 60000)}">'
                         + clr(k.get('color', 'C00000'), k.get('alpha')) + '</a:innerShdw>')
    slide([
        ('ell-shdw-hard', E, L(shadow_xml(dist=10, dir=45, color='C00000'))),
        ('ell-shdw-blur10', E, L(shadow_xml(blurRad=10, color='C00000'))),
        ('ell-shdw-blur8-d6', E, L(shadow_xml(blurRad=8, dist=6, dir=45, color='000000', alpha=0.5))),
        ('ell-shdw-sxsy50-ctr', E, L(shadow_xml(sx=0.5, sy=0.5, algn='ctr', color='C00000'))),
        ('ell-shdw-sy50-b', E, L(shadow_xml(sy=0.5, algn='b', color='C00000'))),
        ('ell-shdw-sy-50-b', E, L(shadow_xml(sy=-0.5, algn='b', color='C00000'))),
        ('ell-shdw-kx30-sy-50-b', E, L(shadow_xml(kx=30, sy=-0.5, algn='b', color='C00000'))),
        ('ell-shdw-persp-ul', E, L(shadow_xml(sx=1, sy=0.23, kx=20, algn='br', dist=1, dir=135, color='C00000'))),
        ('ell-shdw-sx150-tl', E, L(shadow_xml(sx=1.5, algn='tl', color='C00000', alpha=0.5))),
        ('ell-shdw-ky20-l', E, L(shadow_xml(ky=20, algn='l', color='C00000'))),
        ('ell-line-shdw-sy-100-b', E, L(shadow_xml(sy=-1, algn='b', color='C00000', alpha=0.5)), {'line': LINE}),
        ('ell-line-shdw-hard', E, L(shadow_xml(dist=8, dir=45, color='C00000')), {'line': LINE}),
    ])
    slide([
        ('ell-rot30-rws0', E, L(shadow_xml(dist=15, dir=0, rotWithShape=0, color='C00000')), {'rot': 30}),
        ('ell-rot30-rws1', E, L(shadow_xml(dist=15, dir=0, rotWithShape=1, color='C00000')), {'rot': 30}),
        ('ell-rot30-sy50-b-rws0', E, L(shadow_xml(sy=0.5, algn='b', rotWithShape=0, color='C00000')), {'rot': 30}),
        ('ell-rot30-sy50-b-rws1', E, L(shadow_xml(sy=0.5, algn='b', rotWithShape=1, color='C00000')), {'rot': 30}),
        ('rect-rot30-sy50-b-rws0', R, L(shadow_xml(sy=0.5, algn='b', rotWithShape=0, color='C00000')), {'rot': 30}),
        ('rect-rot30-sy50-b-rws1', R, L(shadow_xml(sy=0.5, algn='b', rotWithShape=1, color='C00000')), {'rot': 30}),
        ('ell-rot45-sxsy50-tl-rws0', E, L(shadow_xml(sx=0.5, sy=0.5, algn='tl', rotWithShape=0, color='C00000')), {'rot': 45}),
        ('rect-rot45-sxsy50-tl-rws0', R, L(shadow_xml(sx=0.5, sy=0.5, algn='tl', rotWithShape=0, color='C00000')), {'rot': 45}),
        ('circ-shdw-blur10-d6', C, L(shadow_xml(blurRad=10, dist=6, dir=45, color='000000', alpha=0.6))),
        ('circ-shdw-sy-100-b', C, L(shadow_xml(sy=-1, algn='b', color='C00000', alpha=0.5))),
        ('circ-rot30-sy50-b-rws0', C, L(shadow_xml(sy=0.5, algn='b', rotWithShape=0, color='C00000')), {'rot': 30}),
        ('circ-shdw-persp-ul', C, L(shadow_xml(sx=1, sy=0.23, kx=20, algn='br', dist=1, dir=135, color='C00000'))),
    ])
    slide([
        ('ell-inner-blur10', E, L(INNER(blurRad=10))),
        ('ell-inner-b8-d6-45', E, L(INNER(blurRad=8, dist=6, dir=45))),
        ('ell-inner-b0-d8-45', E, L(INNER(dist=8, dir=45))),
        ('ell-inner-b4-d10-270', E, L(INNER(blurRad=4, dist=10, dir=270))),
        ('circ-inner-b8-d6-45', C, L(INNER(blurRad=8, dist=6, dir=45))),
        ('circ-inner-b20', C, L(INNER(blurRad=20))),
        ('ell-rot30-inner-b0-d8-0', E, L(INNER(dist=8, dir=0)), {'rot': 30}),
        ('ell-line-inner-b6-d4-45', E, L(INNER(blurRad=6, dist=4, dir=45)), {'line': LINE}),
        ('ell-prst-shdw3', E, L(f'<a:prstShdw prst="shdw3" dist="0" dir="0">{clr("C00000")}</a:prstShdw>')),
        ('ell-prst-shdw9', E, L(f'<a:prstShdw prst="shdw9" dist="0" dir="0">{clr("C00000")}</a:prstShdw>')),
        ('ell-prst-shdw13', E, L(f'<a:prstShdw prst="shdw13" dist="{8 * EMU}" dir="2700000">{clr("C00000")}</a:prstShdw>')),
        ('ell-prst-shdw20', E, L(f'<a:prstShdw prst="shdw20" dist="0" dir="0">{clr("C00000", 0.6)}</a:prstShdw>')),
    ])
    prs.save(out)
    json.dump(meta, open(out.rsplit('.', 1)[0] + '.json', 'w'), indent=1)
    print(f'wrote {out}: {len(prs.slides)} slides, {len(meta)} items')


CUSTOM = {
    # cubic blob inside its box (touches no corner, no side exactly)
    'blob': (100, 70, [('M', 50, 5), ('C', 85, 0, 100, 30, 85, 50), ('C', 70, 70, 30, 72, 15, 55), ('C', 0, 40, 15, 10, 50, 5), ('Z',)]),
    # a diamond inset in its path box: path bounds ≠ shape box
    'inset': (100, 100, [('M', 50, 20), ('L', 80, 50), ('L', 50, 80), ('L', 20, 50), ('Z',)]),
}


def cust_xml(key):
    w, h, cmds = CUSTOM[key]
    out = []
    for c in cmds:
        pts = lambda xs: ''.join(f'<a:pt x="{int(xs[i])}" y="{int(xs[i + 1])}"/>' for i in range(0, len(xs), 2))
        if c[0] == 'M':
            out.append(f'<a:moveTo>{pts(c[1:])}</a:moveTo>')
        elif c[0] == 'L':
            out.append(f'<a:lnTo>{pts(c[1:])}</a:lnTo>')
        elif c[0] == 'C':
            out.append(f'<a:cubicBezTo>{pts(c[1:])}</a:cubicBezTo>')
        else:
            out.append('<a:close/>')
    return (f'<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/>'
            f'<a:pathLst><a:path w="{w}" h="{h}">{"".join(out)}</a:path></a:pathLst></a:custGeom>')


def deck4(out):
    """Shadows on other silhouettes: presets that are not boxes (triangle,
    star, arrow, heart, moon) and custGeom curves — one inside its box, one
    inset so its path bounds differ from the shape box; turned (frame = the
    silhouette's bounds?), flipped, outlined, inner shadows."""
    prs = Presentation()
    prs.slide_width, prs.slide_height = Pt(720), Pt(540)
    meta = []
    PR = {'tri': (MSO_SHAPE.ISOSCELES_TRIANGLE, 'triangle'), 'star': (MSO_SHAPE.STAR_5_POINT, 'star5'), 'arrow': (MSO_SHAPE.RIGHT_ARROW, 'rightArrow'),
          'heart': (MSO_SHAPE.HEART, 'heart'), 'moon': (MSO_SHAPE.MOON, 'moon'), 'blob': (None, 'custom:blob'), 'inset': (None, 'custom:inset')}
    LINE = '<a:ln w="25400"><a:solidFill><a:srgbClr val="1F3864"/></a:solidFill></a:ln>'

    def slide(cases, cols=4, cw=180, ch=180):
        s = prs.slides.add_slide(prs.slide_layouts[6])
        for i, c in enumerate(cases):
            name, eff = c[0], c[1]
            kw = c[2] if len(c) > 2 else {}
            kind, preset = PR[name.split('-')[0]]
            w, h = (90, 90) if preset == 'custom:inset' else (100, 70)
            x = (i % cols) * cw + (cw - w) / 2
            y = (i // cols) * ch + (ch - h) / 2
            r = s.shapes.add_shape(kind or MSO_SHAPE.RECTANGLE, Pt(x), Pt(y), Pt(w), Pt(h))
            st = r._element.find('{%s}style' % P)
            if st is not None:
                r._element.remove(st)
            rot = kw.get('rot', 0)
            if rot:
                r.rotation = rot
            if kw.get('flipH'):
                r._element.spPr.find('{%s}xfrm' % A).set('flipH', '1')
            line = LINE if kw.get('line') else '<a:ln><a:noFill/></a:ln>'
            geom = r._element.spPr.find('{%s}prstGeom' % A)
            if kind is None:
                cg = frag(cust_xml(preset.split(':')[1]))[0]
                geom.addprevious(cg)
                geom.getparent().remove(geom)
                geom = cg
            for el in reversed(list(frag(FILL + line + eff))):
                geom.addnext(el)
            m = {'slide': len(prs.slides), 'name': name, 'preset': preset, 'x': x, 'y': y, 'w': w, 'h': h, 'rot': rot, 'effects': eff, 'fill': FILL}
            if kw.get('line'):
                m['line'] = 2
            if kw.get('flipH'):
                m['flipH'] = True
            if kind is None:
                pw, ph, cmds = CUSTOM[preset.split(':')[1]]
                m['custom'] = {'w': pw, 'h': ph, 'cmds': [list(c) for c in cmds]}
            meta.append(m)

    L = lambda xml: f'<a:effectLst>{xml}</a:effectLst>'
    S = lambda **k: L(shadow_xml(color='C00000', **k))
    INNER = lambda **k: L(f'<a:innerShdw blurRad="{int(k.get("blurRad", 0) * EMU)}" dist="{int(k.get("dist", 0) * EMU)}" dir="{int(k.get("dir", 0) * 60000)}">'
                          + clr('C00000') + '</a:innerShdw>')
    slide([
        ('tri-sy50-b', S(sy=0.5, algn='b')),
        ('tri-sxsy50-tl', S(sx=0.5, sy=0.5, algn='tl')),
        ('star-blur8-d6', L(shadow_xml(blurRad=8, dist=6, dir=45, alpha=0.5))),
        ('star-sy-50-b', S(sy=-0.5, algn='b')),
        ('arrow-kx30-sy-50-b', S(kx=30, sy=-0.5, algn='b')),
        ('heart-sy50-b', S(sy=0.5, algn='b')),
        ('moon-sxsy50-r', S(sx=0.5, sy=0.5, algn='r')),
        ('blob-sy50-b', S(sy=0.5, algn='b')),
        ('blob-sxsy50-tl', S(sx=0.5, sy=0.5, algn='tl')),
        ('inset-sxsy50-tl', S(sx=0.5, sy=0.5, algn='tl')),
        ('inset-sy-100-b', S(sy=-1, algn='b', alpha=0.5)),
        ('blob-hard', S(dist=10, dir=45)),
    ])
    slide([
        ('tri-rot30-sy50-b', S(sy=0.5, algn='b'), {'rot': 30}),
        ('tri-rot30-sxsy50-ctr', S(sx=0.5, sy=0.5, algn='ctr'), {'rot': 30}),
        ('tri-rot30-sy50-b-rws1', S(sy=0.5, algn='b', rotWithShape=1), {'rot': 30}),
        ('tri-rot30-flip-sy50-b', S(sy=0.5, algn='b'), {'rot': 30, 'flipH': True}),
        ('star-rot20-sxsy50-tl', S(sx=0.5, sy=0.5, algn='tl'), {'rot': 20}),
        ('arrow-rot60-sy50-b', S(sy=0.5, algn='b'), {'rot': 60}),
        ('heart-rot30-sy-50-b', S(sy=-0.5, algn='b'), {'rot': 30}),
        ('moon-rot45-sxsy50-tl', S(sx=0.5, sy=0.5, algn='tl'), {'rot': 45}),
        ('blob-rot30-sy50-b', S(sy=0.5, algn='b'), {'rot': 30}),
        ('blob-rot30-sxsy50-tl', S(sx=0.5, sy=0.5, algn='tl'), {'rot': 30}),
        ('inset-rot30-sxsy50-tl', S(sx=0.5, sy=0.5, algn='tl'), {'rot': 30}),
        ('heart-rot30-line-sy50-b', S(sy=0.5, algn='b'), {'rot': 30, 'line': True}),
    ])
    slide([
        ('tri-rot30-inner-d8', INNER(dist=8, dir=0), {'rot': 30}),
        ('tri-rot30-flip-inner-d8', INNER(dist=8, dir=0), {'rot': 30, 'flipH': True}),
        ('tri-flip-inner-d8', INNER(dist=8, dir=0), {'flipH': True}),
        ('star-inner-b6-d4', INNER(blurRad=6, dist=4, dir=45)),
        ('arrow-line-inner-b6-d4', INNER(blurRad=6, dist=4, dir=45), {'line': True}),
        ('heart-line-inner-b6-d4', INNER(blurRad=6, dist=4, dir=45), {'line': True}),
        ('moon-inner-b8', INNER(blurRad=8)),
        ('blob-rot30-inner-d8', INNER(dist=8, dir=0), {'rot': 30}),
        ('blob-line-inner-b6-d4', INNER(blurRad=6, dist=4, dir=45), {'line': True}),
        ('inset-inner-b8-d6', INNER(blurRad=8, dist=6, dir=45)),
        ('star-rot20-line-inner-d6', INNER(dist=6, dir=90), {'rot': 20, 'line': True}),
        ('arrow-rot60-inner-d8', INNER(dist=8, dir=0), {'rot': 60}),
    ])
    prs.save(out)
    json.dump(meta, open(out.rsplit('.', 1)[0] + '.json', 'w'), indent=1)
    print(f'wrote {out}: {len(prs.slides)} slides, {len(meta)} items')


if __name__ == '__main__':
    {'deck': deck, 'deck2': deck2, 'deck3': deck3, 'deck4': deck4}[sys.argv[1]](*sys.argv[2:])
