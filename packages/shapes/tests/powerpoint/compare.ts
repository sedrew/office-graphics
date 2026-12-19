/**
 * compare.ts — our DrawingML export (`toDrawingML`) rendered by PowerPoint vs
 * our own SVG render, shape by shape.
 *
 *   bun --conditions=@office-graphics/source packages/shapes/tests/powerpoint/compare.ts build   # deck.json + ours/*.png
 *   bun --conditions=@office-graphics/source packages/shapes/tests/powerpoint/compare.ts score   # pages/*.png → diffs + results.json
 *
 * `compare.sh` chains both around compare.py (pptx + PDF) and PowerPoint.
 * Unlike `reference.py` (PowerPoint's own preset, our renderer), this goes
 * through the export path: every case — plus an `adj` sweep over the presets
 * whose guides `presetAdjToOoxml` maps — is written as the `p:spPr` our
 * `toDrawingML` describes, one shape per slide, and PowerPoint draws it.
 * Output: `tests/.out/compare/` (git-ignored).
 */
import { readdirSync, readFileSync, writeFileSync, existsSync, mkdirSync, statSync, rmSync } from 'node:fs'
import { resolve, dirname } from 'node:path'
import { fileURLToPath } from 'node:url'
import pixelmatch from 'pixelmatch'
import { renderSvg, readPng, writePng, type Canvas } from '@office-graphics/parity-analyze'
import {
  renderShapeSVG,
  toDrawingML,
  type ShapeSpec,
  type DrawingMLShape,
  type DrawingMLShadow,
  type DrawingMLReflection,
  type DrawingMLFillOverlay,
  type DrawingMLPresetShadow,
  type DrawingMLEffect,
  type PresetName,
} from '../../src/index.js'

const HERE = dirname(fileURLToPath(import.meta.url))
const CASES = resolve(HERE, '..', 'cases')
const OUT = resolve(HERE, '..', '.out', 'compare')
/** px per pt (pdftoppm -r 144). */
const SCALE = 2
/** pt margin around each shape's visual box. */
const PAD = 12
const EMU = 12700

interface Item {
  name: string
  spec: ShapeSpec
}

// ── items ───────────────────────────────────────────────────────────────

function corpus(): Item[] {
  return readdirSync(CASES)
    .filter((g) => !g.startsWith('_') && statSync(resolve(CASES, g)).isDirectory())
    .sort()
    .flatMap((g) =>
      readdirSync(resolve(CASES, g))
        .sort()
        .filter((c) => existsSync(resolve(CASES, g, c, 'input.json')))
        .map((c) => ({ name: `${g}/${c}`, spec: JSON.parse(readFileSync(resolve(CASES, g, c, 'input.json'), 'utf8')).spec as ShapeSpec })),
    )
}

/** Non-default `adj` for presets with a guide mapping — the corpus is mostly at defaults. */
const SWEEP: [PresetName, number[]][] = [
  ['roundRect', [0.3]],
  ['round1Rect', [0.3]],
  ['round2SameRect', [0.3, 0.1]],
  ['round2DiagRect', [0.3, 0.1]],
  ['snipRect', [0.3]],
  ['snip1Rect', [0.3]],
  ['snip2SameRect', [0.3, 0.1]],
  ['snip2DiagRect', [0.1, 0.3]],
  ['snipRoundRect', [0.3, 0.2]],
  ['triangle', [0.25]],
  ['parallelogram', [0.4]],
  ['trapezoid', [0.35]],
  ['nonIsoscelesTrapezoid', [0.1, 0.4]],
  ['hexagon', [0.35]],
  ['octagon', [0.2]],
  ['homePlate', [0.3]],
  ['chevron', [0.3]],
  ['plaque', [0.3]],
  ['diagStripe', [0.3]],
  ['cube', [0.4]],
  ['cube2', [0.4]],
  ['bevel', [0.25]],
  ['moon', [0.3]],
  ['mathMinus', [0.15]],
  ['bracketPair', [0.3]],
  ['rightArrow', [0.3, 0.7]],
  ['leftArrow', [0.3, 0.7]],
  ['downArrow', [0.3, 0.7]],
  ['leftRightArrow', [0.3, 0.7]],
  ['wedgeRectCallout', [0.3, 0.8]],
  ['wedgeEllipseCallout', [0.3, 0.8]],
  ['wedgeRoundRectCallout', [0.3, 0.8, 0.3]],
  ['star4', [0.4]],
  ['star5', [0.6]],
  ['star6', [0.6]],
  ['star7', [0.6]],
  ['star8', [0.6]],
  ['star10', [0.6]],
  ['star12', [0.6]],
  ['star16', [0.6]],
  ['pie', [45, 300]],
  ['chord', [30, 240]],
  ['arc2', [30, 200]],
  ['blockArc', [200, 340, 0.15]],
  ['donut', [0.7]],
  // evaluated from the ECMA definition (DEF_DRIVEN)
  ['upArrow', [0.3, 0.7]],
  ['frame', [0.2]],
  ['star24', [0.7]],
  ['teardrop', [1.5]],
  ['plus', [0.4]],
  // no guide mapping → custGeom
  ['can', [0.4]],
]

function sweep(): Item[] {
  return SWEEP.map(([preset, adj]) => ({
    name: `adj/${preset}-${adj.join('_')}`,
    spec: {
      preset,
      w: 144,
      h: 108,
      adj,
      fill: { type: 'solid', color: '#4472C4' },
      stroke: { color: '#2F528F', width: 1 },
    },
  }))
}

function noteOf(spec: ShapeSpec): string | undefined {
  // effect-svg.ts recognises these but does not draw them yet
  const lost = (spec.effects ?? []).filter((e) => e.kind === 'softEdge' || e.kind === 'reflection').map((e) => e.kind)
  return lost.length ? `not rendered by us: ${[...new Set(lost)].join(', ')}` : undefined
}

// ── DrawingML → p:spPr XML ──────────────────────────────────────────────

const emu = (pt: number) => Math.round(pt * EMU)

function hex(c: string): string {
  let s = c.replace('#', '').toUpperCase()
  if (s.length === 3) s = s[0] + s[0] + s[1] + s[1] + s[2] + s[2]
  return s
}

const clr = (c: string, alpha?: number) =>
  `<a:srgbClr val="${hex(c)}">${alpha != null && alpha < 1 ? `<a:alpha val="${Math.round(alpha * 100000)}"/>` : ''}</a:srgbClr>`

/** `M L C Q Z` SVG path (as `toD` writes it) → DrawingML path commands, coordinates ×k. */
function pathXml(d: string, k: number): string {
  const tok = d.match(/[MLCQZ]|-?\d*\.?\d+(?:e[-+]?\d+)?/gi) ?? []
  const pt = (i: number) => `<a:pt x="${Math.round(Number(tok[i]) * k)}" y="${Math.round(Number(tok[i + 1]) * k)}"/>`
  let out = ''
  for (let i = 0; i < tok.length; ) {
    const c = tok[i++].toUpperCase()
    if (c === 'Z') out += '<a:close/>'
    else if (c === 'M') (out += `<a:moveTo>${pt(i)}</a:moveTo>`), (i += 2)
    else if (c === 'L') (out += `<a:lnTo>${pt(i)}</a:lnTo>`), (i += 2)
    else if (c === 'Q') (out += `<a:quadBezTo>${pt(i)}${pt(i + 2)}</a:quadBezTo>`), (i += 4)
    else if (c === 'C') (out += `<a:cubicBezTo>${pt(i)}${pt(i + 2)}${pt(i + 4)}</a:cubicBezTo>`), (i += 6)
    else throw new Error(`unsupported path token ${c} in ${d.slice(0, 60)}`)
  }
  return out
}

/** SVG dash list → (dash, space) pairs; an odd list repeats, as in SVG. */
function pairs(a: number[]): [number, number][] {
  const v = a.length % 2 ? [...a, ...a] : a
  const out: [number, number][] = []
  for (let i = 0; i < v.length; i += 2) out.push([v[i], v[i + 1]])
  return out
}

function spPr(d: DrawingMLShape, off: { x: number; y: number }, w: number, h: number): string {
  const xf =
    `<a:xfrm${d.rotation ? ` rot="${Math.round(d.rotation * 60000)}"` : ''}${d.flipH ? ' flipH="1"' : ''}${d.flipV ? ' flipV="1"' : ''}>` +
    `<a:off x="${emu(off.x)}" y="${emu(off.y)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm>`
  const g = d.geometry
  const geom =
    'preset' in g
      ? `<a:prstGeom prst="${g.preset}"><a:avLst>${Object.entries(g.av ?? {})
          .map(([n, v]) => `<a:gd name="${n}" fmla="val ${v}"/>`)
          .join('')}</a:avLst></a:prstGeom>`
      : `<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="l" t="t" r="r" b="b"/><a:pathLst>${g.custom
          .map(
            (p) =>
              `<a:path w="${Math.round(p.w * 100)}" h="${Math.round(p.h * 100)}"${p.fill ? ` fill="${p.fill}"` : ''}${p.stroke === false ? ' stroke="0"' : ''}>${pathXml(p.d, 100)}</a:path>`,
          )
          .join('')}</a:pathLst></a:custGeom>`
  const f = d.fill
  const fill =
    f.type === 'none'
      ? '<a:noFill/>'
      : f.type === 'solid'
        ? `<a:solidFill>${clr(f.color, f.alpha)}</a:solidFill>`
        : `<a:gradFill rotWithShape="1"><a:gsLst>${f.stops
            .map((s) => `<a:gs pos="${Math.round(s.offset * 100000)}">${clr(s.color, s.alpha)}</a:gs>`)
            .join('')}</a:gsLst><a:lin ang="${Math.round((((f.angle % 360) + 360) % 360) * 60000)}" scaled="1"/></a:gradFill>`
  const l = d.line
  const ln = !l
    ? '<a:ln><a:noFill/></a:ln>'
    : `<a:ln w="${emu(l.width)}"${l.cap ? ` cap="${{ butt: 'flat', round: 'rnd', square: 'sq' }[l.cap]}"` : ''}>` +
      `<a:solidFill>${clr(l.color, l.alpha)}</a:solidFill>` +
      (l.dash?.length
        ? `<a:custDash>${pairs(l.dash)
            .map(([a, b]) => `<a:ds d="${Math.round((a / l.width) * 100000)}" sp="${Math.round((b / l.width) * 100000)}"/>`)
            .join('')}</a:custDash>`
        : '') +
      (l.join ? (l.join === 'miter' ? '<a:miter lim="800000"/>' : `<a:${l.join}/>`) : '') +
      '</a:ln>'
  const fx = effectsXml(d)
  return `<p:spPr xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${xf}${geom}${fill}${ln}${fx}</p:spPr>`
}

// ── effects (a:effectLst / a:effectDag) ──────────────────────────────────

const ang = (deg: number) => Math.round((((deg % 360) + 360) % 360) * 60000)
const pct = (v: number) => Math.round(v * 100000)
const skew = (deg: number) => Math.round(deg * 60000)

function shadowXml(tag: 'outerShdw' | 'innerShdw', s: DrawingMLShadow): string {
  const shape = s.sx != null ? ` sx="${pct(s.sx)}" sy="${pct(s.sy!)}" kx="${skew(s.kx!)}" ky="${skew(s.ky!)}" algn="${s.algn}"` : tag === 'outerShdw' ? ' algn="ctr"' : ''
  const rws = tag === 'outerShdw' ? ` rotWithShape="${s.rotWithShape ? 1 : 0}"` : ''
  return `<a:${tag} blurRad="${emu(s.blur)}" dist="${emu(s.dist)}" dir="${ang(s.dir)}"${shape}${rws}>${clr(s.color, s.alpha)}</a:${tag}>`
}

function reflectionXml(r: DrawingMLReflection): string {
  return (
    `<a:reflection blurRad="${emu(r.blur)}" stA="${pct(r.startAlpha)}" stPos="${pct(r.startPos ?? 0)}" endA="${pct(r.endAlpha)}" endPos="${pct(r.endPos ?? 1)}"` +
    ` dist="${emu(r.dist)}" dir="${ang(r.dir ?? 90)}" fadeDir="${ang(r.fadeDir ?? 90)}" sx="${pct(r.sx ?? 1)}" sy="${pct(r.sy ?? -1)}"` +
    ` kx="${skew(r.kx ?? 0)}" ky="${skew(r.ky ?? 0)}" algn="${r.algn ?? 'bl'}" rotWithShape="${r.rotWithShape ? 1 : 0}"/>`
  )
}

function overlayXml(o: DrawingMLFillOverlay): string {
  const f = o.fill
  const fill =
    f.type === 'solid'
      ? `<a:solidFill>${clr(f.color, f.alpha)}</a:solidFill>`
      : `<a:gradFill rotWithShape="1"><a:gsLst>${f.stops.map((s) => `<a:gs pos="${pct(s.offset)}">${clr(s.color, s.alpha)}</a:gs>`).join('')}</a:gsLst><a:lin ang="${ang(f.angle)}" scaled="1"/></a:gradFill>`
  return `<a:fillOverlay blend="${o.blend}">${fill}</a:fillOverlay>`
}

const prstShdwXml = (p: DrawingMLPresetShadow) => `<a:prstShdw prst="shdw${p.preset}" dist="${emu(p.dist)}" dir="${ang(p.dir)}">${clr(p.color, p.alpha)}</a:prstShdw>`

function effectXml(e: DrawingMLEffect): string {
  switch (e.el) {
    case 'outerShdw':
    case 'innerShdw':
      return shadowXml(e.el, e.value)
    case 'glow':
      return `<a:glow rad="${emu(e.value.rad)}">${clr(e.value.color, e.value.alpha)}</a:glow>`
    case 'softEdge':
      return `<a:softEdge rad="${emu(e.rad)}"/>`
    case 'reflection':
      return reflectionXml(e.value)
    case 'blur':
      return `<a:blur rad="${emu(e.rad)}" grow="${e.grow ? 1 : 0}"/>`
    case 'prstShdw':
      return prstShdwXml(e.value)
    case 'fillOverlay':
      return overlayXml(e.value)
    case 'effectDag':
      return `<a:cont type="${e.value.type}">${e.value.effects.map(effectXml).join('')}</a:cont>`
  }
}

/** `a:effectDag` when the shape has one, else `a:effectLst` (children in schema order). */
function effectsXml(d: DrawingMLShape): string {
  if (d.effectDag) return `<a:effectDag type="${d.effectDag.type}">${d.effectDag.effects.map(effectXml).join('')}</a:effectDag>`
  const fxs = [
    d.blur ? `<a:blur rad="${emu(d.blur.rad)}" grow="${d.blur.grow ? 1 : 0}"/>` : '',
    d.fillOverlay ? overlayXml(d.fillOverlay) : '',
    d.glow ? `<a:glow rad="${emu(d.glow.rad)}">${clr(d.glow.color, d.glow.alpha)}</a:glow>` : '',
    d.innerShadow ? shadowXml('innerShdw', d.innerShadow) : '',
    d.shadow ? shadowXml('outerShdw', d.shadow) : '',
    d.presetShadow ? prstShdwXml(d.presetShadow) : '',
    d.reflection ? reflectionXml(d.reflection) : '',
    d.softEdge != null ? `<a:softEdge rad="${emu(d.softEdge)}"/>` : '',
  ].join('')
  return fxs ? `<a:effectLst>${fxs}</a:effectLst>` : ''
}

// ── build ───────────────────────────────────────────────────────────────

const safe = (name: string) => name.replace(/[^\w.-]+/g, '__')

function build(): void {
  rmSync(OUT, { recursive: true, force: true })
  mkdirSync(resolve(OUT, 'ours'), { recursive: true })
  const items = [...corpus(), ...sweep()]
  const shapes = items.map((it) => {
    const { svg } = renderShapeSVG(it.spec, { padding: PAD, id: 'c' })
    const vb = svg.match(/viewBox="([-\d.]+) ([-\d.]+) ([\d.]+) ([\d.]+)"/)!.slice(1).map(Number)
    const png = renderSvg(svg, { zoom: SCALE })
    writePng(resolve(OUT, 'ours', `${safe(it.name)}.png`), png.w, png.h, png.data)
    const dml = toDrawingML(it.spec)
    return {
      name: it.name,
      file: safe(it.name),
      note: noteOf(it.spec),
      geometry: 'preset' in dml.geometry ? `${dml.geometry.preset}${dml.geometry.av ? ' ' + JSON.stringify(dml.geometry.av) : ''}` : 'custGeom',
      vb: { w: vb[2], h: vb[3] },
      // the shape box sits at -viewBox.xy so the slide's top-left = the SVG's
      spPr: spPr(dml, { x: -vb[0], y: -vb[1] }, it.spec.w, it.spec.h),
    }
  })
  const slide = {
    w: Math.max(72, Math.ceil(Math.max(...shapes.map((s) => s.vb.w)))),
    h: Math.max(72, Math.ceil(Math.max(...shapes.map((s) => s.vb.h)))),
  }
  writeFileSync(resolve(OUT, 'deck.json'), JSON.stringify({ slide, emuPerPt: EMU, shapes }, null, 1))
  console.log(`deck.json — ${shapes.length} shapes (${items.length - SWEEP.length} cases + ${SWEEP.length} adj sweep), slide ${slide.w}×${slide.h} pt`)
}

// ── score ───────────────────────────────────────────────────────────────

function crop(c: Canvas, w: number, h: number): Uint8Array {
  const out = new Uint8Array(w * h * 4).fill(255)
  for (let y = 0; y < Math.min(h, c.h); y++) {
    const n = Math.min(w, c.w) * 4
    out.set(c.data.subarray(y * c.w * 4, y * c.w * 4 + n), y * w * 4)
  }
  return out
}

/** Pixels painted (not near-white) in either image — the denominator of match %. */
function inkUnion(a: Uint8Array, b: Uint8Array): number {
  let n = 0
  for (let i = 0; i < a.length; i += 4) {
    if (765 - a[i] - a[i + 1] - a[i + 2] > 24 || 765 - b[i] - b[i + 1] - b[i + 2] > 24) n++
  }
  return n
}

function score(): void {
  const deck = JSON.parse(readFileSync(resolve(OUT, 'deck.json'), 'utf8')) as {
    shapes: { name: string; file: string; note?: string; geometry: string }[]
  }
  const pages = readdirSync(resolve(OUT, 'pages'))
    .filter((f) => f.endsWith('.png'))
    .sort((a, b) => Number(a.match(/(\d+)\.png$/)![1]) - Number(b.match(/(\d+)\.png$/)![1]))
  if (pages.length !== deck.shapes.length) throw new Error(`${pages.length} PowerPoint pages for ${deck.shapes.length} shapes`)
  mkdirSync(resolve(OUT, 'pptx'), { recursive: true })
  mkdirSync(resolve(OUT, 'diff'), { recursive: true })
  const results = deck.shapes.map((s, i) => {
    const ours = readPng(resolve(OUT, 'ours', `${s.file}.png`))
    const ppt = crop(readPng(resolve(OUT, 'pages', pages[i])), ours.w, ours.h)
    const mine = crop(ours, ours.w, ours.h)
    writePng(resolve(OUT, 'pptx', `${s.file}.png`), ours.w, ours.h, ppt)
    const diff = new Uint8Array(ours.w * ours.h * 4)
    const changed = pixelmatch(mine, ppt, diff, ours.w, ours.h, { threshold: 0.1, includeAA: false })
    writePng(resolve(OUT, 'diff', `${s.file}.png`), ours.w, ours.h, diff)
    const ink = inkUnion(mine, ppt)
    return { ...s, match: ink ? Math.max(0, 100 * (1 - changed / ink)) : 100 }
  })
  writeFileSync(resolve(OUT, 'results.json'), JSON.stringify(results, null, 1))
  const sorted = [...results].sort((a, b) => a.match - b.match)
  const at = (t: number) => results.filter((r) => r.match >= t).length
  console.log(`${results.length} shapes · ≥99 %: ${at(99)} · ≥97 %: ${at(97)} · ≥90 %: ${at(90)}`)
  for (const r of sorted.slice(0, 30)) console.log(`  ${r.match.toFixed(1).padStart(5)} %  ${r.name}  [${r.geometry}]${r.note ? '  — ' + r.note : ''}`)
}

const cmd = process.argv[2]
if (cmd === 'build') build()
else if (cmd === 'score') score()
else throw new Error('usage: compare.ts build | score')
