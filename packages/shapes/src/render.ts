/**
 * render.ts — `ShapeSpec` → a self-contained SVG string.
 *
 * Mirrors `charts`' `renderChartSVG`: geometry from `core`, a `PathCmd[] → d`
 * serialiser shared with `charts`, effects as a `<filter>`. Output is one
 * `<path>` (plus optional gradient / filter defs) sized to the shape and any
 * effect bleed.
 */
import { toD } from '@office-graphics/core/path/to-d.js'
import { pathBBox, transformPath, arcsToCubics } from '@office-graphics/core/path/ops.js'
import type { Box, PathCmd } from '@office-graphics/core/geometry/types.js'
import {
  PRESET_PATTERNS,
  PATTERN_PIXEL,
  dashLengths,
  svgDashArray,
  compoundStrokes,
  lineEndGeometry,
  pathEnds,
  trimPathEnds,
} from '@office-graphics/core/shape/index.js'
import { resolveGeometry } from './geometry.js'
import { renderEffects, hasEffects } from './effect-svg.js'
import type { Fill, PatternFill, ShapeSpec, Stroke } from './spec.js'
import { resolveShapeColors } from './color.js'
import { stopsXml, linearFill, pathFill, pictureFill, type FillOut } from './fill-svg.js'

/** Default autoshape fill when a spec omits `fill`. */
export const DEFAULT_FILL = '#CAD8EF'

export interface RenderOpts {
  /** Extra transparent margin around everything, pt. Default 0. */
  padding?: number
  /** Override the emitted `width`/`height` attributes (pt). Default = viewBox size. */
  width?: number
  height?: number
  /** DOM id stem for gradient / filter defs. Default `"s"`. */
  id?: string
  /**
   * How shadows and glow are drawn. `'filter'` (default): SVG `<filter>`s.
   * `'vector'`: no filters — masks of stepped hard outlines
   * (`effect-vector.ts`), for svg-to-pdfkit / PDF and other consumers that
   * drop `<filter>`.
   */
  effects?: 'filter' | 'vector'
  /**
   * Where the shape sits on its slide, pt. Pattern fills are anchored to the
   * slide's origin (PowerPoint), so this keeps their phase; default (0, 0).
   */
  at?: { x: number; y: number }
  /**
   * The enclosing group's fill, for a shape whose fill is `{ type: 'group' }`
   * (`a:grpFill`): the fill and the group's box in this shape's coordinates
   * (pt; default the shape's own box). No group fill → no fill.
   */
  groupFill?: { fill: Fill | null; box?: Box }
  /**
   * Animation-ready SVG: the drawing is wrapped in `<g data-og-role="shape">`
   * (`id` / `data-name` from `name`) holding `<g data-og-role="body">` (fill,
   * line, effects), with hints — `data-og-bbox` (the turned / flipped
   * geometry, line included, no effects), `data-og-bbox-fx` (with effects:
   * clip a wipe / fly to it, or the shadow is cut), `data-og-origin` (the
   * rotation / zoom centre: the shape box's centre, as PowerPoint), and
   * `data-og-rotation` / `data-og-flip`. Off by default: the output is
   * byte-for-byte the plain one.
   */
  animatable?: boolean
  /** Object name (`p:cNvPr/@name`): the shape group's `id` and `data-name` (animatable only). */
  name?: string
}

/** Geometry hints of an animatable render, pt in the SVG's user space. */
export interface ShapeAnimHints {
  /** `[x, y, w, h]`: the drawn shape (turned / flipped, line half-width included), no effects. */
  bbox: [number, number, number, number]
  /** `[x, y, w, h]`: with effects (shadow, glow, reflection, soft edge, blur). */
  bboxFx: [number, number, number, number]
  /** Rotation / zoom centre: the shape box's centre (unchanged by its own rotation / flip). */
  origin: { x: number; y: number }
  rotation: number
  flipH: boolean
  flipV: boolean
}

export interface RenderResult {
  svg: string
  width: number
  height: number
  /** `animatable` only. */
  anim?: ShapeAnimHints
}

/** An 8 × 8 preset pattern as an SVG `<pattern>` (1 pt pixels, anchored at the drawing's origin). */
function patternDef(p: PatternFill, id: string, at = { x: 0, y: 0 }): string {
  const bits = PRESET_PATTERNS[p.preset] ?? PRESET_PATTERNS.pct50
  const s = 8 * PATTERN_PIXEL
  let rects = ''
  bits.forEach((row, y) => {
    // one rect per run of set bits in the row
    let x = 0
    while (x < 8) {
      if (row & (0x80 >> x)) {
        let e = x
        while (e < 8 && row & (0x80 >> e)) e++
        rects += `<rect x="${x * PATTERN_PIXEL}" y="${y * PATTERN_PIXEL}" width="${(e - x) * PATTERN_PIXEL}" height="${PATTERN_PIXEL}"/>`
        x = e
      } else x++
    }
  })
  return (
    `<pattern id="${id}" patternUnits="userSpaceOnUse" x="${numAttr(-at.x)}" y="${numAttr(-at.y)}" width="${s}" height="${s}">` +
    `<rect width="${s}" height="${s}" fill="${p.bg ?? '#FFFFFF'}"/><g fill="${p.fg ?? '#000000'}">${rects}</g></pattern>`
  )
}

// two stops at 0 / 100 %: PowerPoint blends in linear RGB (sampled into sRGB stops)
const gradientStops = (f: { stops: Parameters<typeof stopsXml>[0] }) => stopsXml(f.stops)

interface FillEnv {
  idBase: string
  defs: string[]
  at?: { x: number; y: number }
  /** The box the fill spans — the shape's, unless a group fill brings its own. */
  box: Box
  own: boolean
  d: string
  rotation?: number
  groupFill?: RenderOpts['groupFill']
}

function fillAttrs(fill: Fill | null | undefined, env: FillEnv): FillOut {
  const { idBase, defs, at } = env
  if (fill === null) return { attr: 'fill="none"' }
  const f = fill ?? { type: 'solid' as const, color: DEFAULT_FILL }
  if (f.type === 'solid') {
    return { attr: `fill="${f.color}"${f.alpha != null && f.alpha < 1 ? ` fill-opacity="${f.alpha}"` : ''}` }
  }
  if (f.type === 'pattern') {
    defs.push(patternDef(f, `${idBase}-patt`, at))
    return { attr: `fill="url(#${idBase}-patt)"` }
  }
  if (f.type === 'group') {
    const g = env.groupFill
    if (!g || g.fill === null || g.fill?.type === 'group') return { attr: 'fill="none"' }
    return fillAttrs(g.fill, { ...env, idBase: `${idBase}-grp`, box: g.box ?? env.box, own: !g.box })
  }
  const ctx = { box: env.box, d: env.d, id: `${idBase}-${f.type === 'picture' ? 'pic' : 'grad'}`, defs, rotation: env.rotation }
  if (f.type === 'pathGradient') return pathFill(f, ctx)
  if (f.type === 'picture') return pictureFill(f, ctx)
  // off the axes the line must reach the corners: user space over the box
  if (f.angle % 90 !== 0 || f.scaled === false || f.tile || (f.rotWithShape === false && env.rotation) || !env.own) return linearFill(f, ctx)
  const id = `${idBase}-grad`
  // DrawingML angle: degrees clockwise from +x. gradientTransform rotates the
  // default (left→right) vector about the box centre.
  defs.push(
    `<linearGradient id="${id}" gradientUnits="objectBoundingBox" x1="0" y1="0" x2="1" y2="0" ` +
      `gradientTransform="rotate(${f.angle} 0.5 0.5)">${gradientStops(f)}</linearGradient>`,
  )
  return { attr: `fill="url(#${id})"` }
}

/** Base solid colour for face shading — the spec's solid fill, else the default. */
function shadeBase(fill: Fill | null | undefined): string {
  return fill && fill.type === 'solid' ? (fill.color as string) : DEFAULT_FILL
}

/** DrawingML path-fill modifiers on an `#rgb` / `#rrggbb` colour: `k < 1`
 *  scales the channels (`darken` 0.6, `darkenLess` 0.8); `k > 1` tints toward
 *  white by `k − 1` (`lightenLess` 1.2, `lighten` 1.4) — both measured off a
 *  PowerPoint export. Multiplying for `k > 1` clips and shifts the hue. */
function shade(hex: string, k: number): string {
  let s = hex.replace('#', '')
  if (s.length === 3) s = s[0] + s[0] + s[1] + s[1] + s[2] + s[2]
  if (s.length !== 6) return hex
  const ch = (i: number) => {
    const c = parseInt(s.slice(i, i + 2), 16)
    const v = Math.round(Math.min(255, Math.max(0, k <= 1 ? c * k : c + (255 - c) * (k - 1))))
    return v.toString(16).padStart(2, '0')
  }
  return `#${ch(0)}${ch(2)}${ch(4)}`
}

/**
 * The line's paint: its colour, or a gradient across the stroked outline's box
 * (PowerPoint spans the outer edges of the line) / a preset pattern.
 */
function strokePaint(stroke: Stroke, box: Box, idBase: string, defs: string[], at?: { x: number; y: number }): string {
  const p = stroke.paint
  if (!p) return `stroke="${stroke.color}"`
  if (p.type === 'pattern') {
    defs.push(patternDef(p, `${idBase}-lnpatt`, at))
    return `stroke="url(#${idBase}-lnpatt)"`
  }
  const w = stroke.width ?? 1
  const b = { x: box.x - w / 2, y: box.y - w / 2, w: box.w + w, h: box.h + w }
  const cx = b.x + b.w / 2
  const cy = b.y + b.h / 2
  defs.push(
    `<linearGradient id="${idBase}-lngrad" gradientUnits="userSpaceOnUse" x1="${numAttr(b.x)}" y1="${numAttr(cy)}" x2="${numAttr(b.x + b.w)}" y2="${numAttr(cy)}" ` +
      `gradientTransform="rotate(${p.angle} ${numAttr(cx)} ${numAttr(cy)})">${gradientStops(p)}</linearGradient>`,
  )
  return `stroke="url(#${idBase}-lngrad)"`
}

/** Stroke attributes (`width` overrides the stroke's own — for compound bands). */
function strokeAttrs(stroke: Stroke | null | undefined, paint?: string, width?: number): string {
  if (!stroke) return ''
  const w = width ?? stroke.width ?? 1
  const parts = [paint ?? `stroke="${stroke.color}"`, `stroke-width="${numAttr(w)}"`]
  if (stroke.alpha != null && stroke.alpha < 1) parts.push(`stroke-opacity="${stroke.alpha}"`)
  // presets are multiples of the full line width; dashes include their caps
  const dash = svgDashArray(dashLengths(stroke.dash, stroke.width ?? 1), w, stroke.cap)
  if (dash.length) parts.push(`stroke-dasharray="${dash.map(numAttr).join(' ')}"`)
  if (stroke.cap) parts.push(`stroke-linecap="${stroke.cap}"`)
  if (stroke.join) parts.push(`stroke-linejoin="${stroke.join}"`)
  if (stroke.miterLimit != null) parts.push(`stroke-miterlimit="${numAttr(Math.max(1, stroke.miterLimit))}"`)
  return ' ' + parts.join(' ')
}

/** Does the line need more than one plain SVG stroke (compound, inner alignment, arrow ends)? */
function complexStroke(s: Stroke | null | undefined): boolean {
  if (!s) return false
  return (!!s.compound && s.compound !== 'sng') || s.align === 'in' || (!!s.head && s.head.type !== 'none') || (!!s.tail && s.tail.type !== 'none')
}

/**
 * The line as separate elements: compound bands / an inner offset as strokes
 * of the offset outline, the path trimmed under arrow heads, and the heads
 * themselves (filled, or stroked for the open `arrow`).
 */
function strokeElements(stroke: Stroke, cmds: PathCmd[], paint: string): string {
  const w = stroke.width ?? 1
  let path = cmds
  const ends = pathEnds(cmds)
  const heads: string[] = []
  const solid = (stroke.paint ? paint.replace('stroke=', 'fill=') : `fill="${stroke.color}"`) + (stroke.alpha != null && stroke.alpha < 1 ? ` fill-opacity="${stroke.alpha}"` : '')
  if (ends) {
    let startBy = 0
    let endBy = 0
    for (const [end, at, isHead] of [[stroke.head, ends.start, true], [stroke.tail, ends.end, false]] as const) {
      if (!end || end.type === 'none') continue
      const g = lineEndGeometry(end, w, at.p, at.dir)
      if (!g) continue
      if (isHead) startBy = g.setback
      else endBy = g.setback
      if (g.fill) heads.push(`<path d="${toD(g.fill)}" ${solid}/>`)
      if (g.stroke)
        heads.push(`<path d="${toD(g.stroke.cmds)}" fill="none" ${paint} stroke-width="${numAttr(g.stroke.width)}" stroke-linecap="round" stroke-linejoin="miter"${stroke.alpha != null && stroke.alpha < 1 ? ` stroke-opacity="${stroke.alpha}"` : ''}/>`)
    }
    if (startBy || endBy) path = trimPathEnds(cmds, startBy, endBy)
  }
  const bands = compoundStrokes(path, w, stroke.compound, stroke.align)
  return bands.map((b) => `<path d="${toD(b.cmds)}" fill="none"${strokeAttrs(stroke, paint, b.width)}/>`).join('') + heads.join('')
}

const numAttr = (v: number) => String(Math.round(v * 1000) / 1000)

function unionBox(a: Box, b: Box): Box {
  const x = Math.min(a.x, b.x)
  const y = Math.min(a.y, b.y)
  return { x, y, w: Math.max(a.x + a.w, b.x + b.w) - x, h: Math.max(a.y + a.h, b.y + b.h) - y }
}

export function renderShapeSVG(specIn: ShapeSpec, opts: RenderOpts = {}): RenderResult {
  // theme / preset / system colours + their transforms → sRGB hex
  const spec = resolveShapeColors(specIn)
  const idBase = opts.id ?? 's'
  const geom = resolveGeometry(spec)
  const d = toD(geom.path)

  const shapeBox: Box = { x: 0, y: 0, w: spec.w, h: spec.h }
  const pathBox = pathBBox(geom.path)

  const defs: string[] = []
  const withFx = hasEffects(geom.effects)
  const grp = opts.groupFill && { ...opts.groupFill, fill: opts.groupFill.fill && resolveShapeColors({ ...specIn, fill: opts.groupFill.fill }).fill! }
  const fillOut = fillAttrs(spec.fill, { idBase, defs, at: opts.at, box: shapeBox, own: true, d, rotation: spec.rotation, groupFill: grp })
  const fill = fillOut.attr
  const fillRule = spec.fillRule && spec.fillRule !== 'nonzero' ? ` fill-rule="${spec.fillRule}"` : ''
  // a fill drawn as elements (path / picture fills): under the outline, clipped to it
  let fillLayer = ''
  if (fillOut.layer && geom.paint?.fill !== false) {
    defs.push(`<clipPath id="${idBase}-clip"><path d="${d}"${spec.fillRule === 'evenodd' ? ' clip-rule="evenodd"' : ''}/></clipPath>`)
    fillLayer = `<g clip-path="url(#${idBase}-clip)">${fillOut.layer}</g>`
  }
  // the line: one plain SVG stroke when it can be, else separate elements
  const st = spec.stroke ? { join: 'round' as const, ...spec.stroke } : null
  const paint = st ? strokePaint(st, pathBox, idBase, defs, opts.at) : undefined
  const complex = complexStroke(st)
  const stroke = st && !complex ? strokeAttrs(st, paint) : ''
  const lineEls = st && complex ? strokeElements(st, geom.path, paint!) : ''
  // face edges and detail lines: always a plain stroke
  const plain = st ? strokeAttrs(st, paint) : ''

  const turned = spec.rotation != null && spec.rotation % 360 !== 0
  const cx = numAttr(spec.w / 2)
  const cy = numAttr(spec.h / 2)
  const flipped = spec.flipH || spec.flipV
  const rot = flipped
    ? ` transform="translate(${cx} ${cy})${turned ? ` rotate(${spec.rotation})` : ''} scale(${spec.flipH ? -1 : 1} ${spec.flipV ? -1 : 1}) translate(-${cx} -${cy})"`
    : turned
      ? ` transform="rotate(${spec.rotation} ${cx} ${cy})"`
      : ''

  // face shading (cube / bevel / can): paint each shade region over the base,
  // outlined like the silhouette — PowerPoint strokes the face edges too
  const shadePaths =
    spec.fill === null
      ? ''
      : (geom.shades ?? [])
          .map(
            (s) =>
              `<path d="${toD(s.path)}" fill="${shade(shadeBase(spec.fill), s.k)}"${s.stroke === false ? '' : plain}/>`,
          )
          .join('')
  // stroke-only detail lines (DrawingML `fill="none"` paths)
  const detailPath = geom.details?.length && plain ? `<path d="${toD(geom.details)}" fill="none"${plain}/>` : ''

  // the drawn shape (turned / flipped), then the effects layered around it
  const body = `<g${rot}>${fillLayer}<path d="${d}" ${geom.paint?.fill === false ? 'fill="none"' : fill}${fillRule}${geom.paint?.stroke === false ? '' : stroke}/>${shadePaths}${detailPath}${geom.paint?.stroke === false ? '' : lineEls}</g>`
  // detail lines may reach past the silhouette (a line callout's leader)
  let view = geom.details?.length ? unionBox(unionBox(shapeBox, pathBox), pathBBox(geom.details)) : unionBox(shapeBox, pathBox)
  let content = body
  if (withFx) {
    // the fill and the line apart (inner shadows sit between them)
    const lined = !!st && geom.paint?.stroke !== false
    const parts = lined
      ? {
          fill: `<g${rot}>${fillLayer}<path d="${d}" ${geom.paint?.fill === false ? 'fill="none"' : fill}${fillRule}/>${spec.fill === null ? '' : (geom.shades ?? []).map((s) => `<path d="${toD(s.path)}" fill="${shade(shadeBase(spec.fill), s.k)}"/>`).join('')}</g>`,
          line: `<g${rot}>${stroke ? `<path d="${d}" fill="none"${stroke}/>` : ''}${spec.fill === null ? '' : (geom.shades ?? []).filter((s) => s.stroke !== false).map((s) => `<path d="${toD(s.path)}" fill="none"${plain}/>`).join('')}${detailPath}${lineEls}</g>`,
        }
      : undefined
    // shadows / reflections anchor on the silhouette's own bounds (any geometry);
    // turned: flip about the centre, then turn (as `rot` draws it) — arcs as
    // cubics, `transformPath` does not turn an `A`
    let turnedBounds: Box | undefined
    if (turned) {
      const a = (spec.rotation! * Math.PI) / 180
      const c = Math.cos(a)
      const sn = Math.sin(a)
      const ox = spec.w / 2
      const oy = spec.h / 2
      const fx = spec.flipH ? -1 : 1
      const fy = spec.flipV ? -1 : 1
      turnedBounds = pathBBox(transformPath([c * fx, sn * fx, -sn * fy, c * fy, ox - c * fx * ox + sn * fy * oy, oy - sn * fx * ox - c * fy * oy], arcsToCubics(geom.path)))
    }
    const fx = renderEffects(geom.effects, {
      id: idBase,
      body,
      parts,
      bounds: { own: pathBox, ...(turnedBounds ? { turned: turnedBounds } : {}) },
      flipH: spec.flipH,
      flipV: spec.flipV,
      box: shapeBox,
      edge: st && geom.paint?.stroke !== false ? (st.width ?? 1) / 2 : 0,
      bbox: unionBox(shapeBox, pathBox),
      rotation: turned ? spec.rotation! : 0,
      clip: `<path d="${d}"${spec.fillRule === 'evenodd' ? ' clip-rule="evenodd"' : ''}${rot}/>`,
      vector:
        opts.effects === 'vector'
          ? {
              d,
              fillRule: spec.fillRule === 'evenodd' ? 'evenodd' : 'nonzero',
              filled: spec.fill !== null && geom.paint?.fill !== false,
              strokeWidth: st && geom.paint?.stroke !== false ? (st.width ?? 1) : 0,
              turn: rot,
            }
          : undefined,
    })
    defs.push(...fx.defs)
    content = fx.markup
    view = unionBox(view, fx.extent)
  }
  let anim: ShapeAnimHints | undefined
  if (opts.animatable) {
    // the geometry as drawn: flip about the centre, then turn (as `rot` draws it)
    const a = ((spec.rotation ?? 0) * Math.PI) / 180
    const c = Math.cos(a)
    const sn = Math.sin(a)
    const ox = spec.w / 2
    const oy = spec.h / 2
    const fx = spec.flipH ? -1 : 1
    const fy = spec.flipV ? -1 : 1
    const m: [number, number, number, number, number, number] = [c * fx, sn * fx, -sn * fy, c * fy, ox - c * fx * ox + sn * fy * oy, oy - sn * fx * ox - c * fy * oy]
    const geo = geom.details?.length ? [...geom.path, ...geom.details] : geom.path
    const g = pathBBox(transformPath(m, arcsToCubics(geo)))
    const e = st && geom.paint?.stroke !== false ? (st.width ?? 1) / 2 : 0
    const b: Box = { x: g.x - e, y: g.y - e, w: g.w + 2 * e, h: g.h + 2 * e }
    const bf = withFx ? unionBox(b, view) : b
    const arr = (q: Box): [number, number, number, number] => [q.x, q.y, q.w, q.h]
    anim = { bbox: arr(b), bboxFx: arr(bf), origin: { x: ox, y: oy }, rotation: spec.rotation ?? 0, flipH: !!spec.flipH, flipV: !!spec.flipV }
    const name = opts.name != null ? ` id="${escAttr(opts.name)}" data-name="${escAttr(opts.name)}"` : ''
    const nums = (q: number[]) => q.map(numAttr).join(' ')
    content =
      `<g data-og-role="shape"${name} data-og-bbox="${nums(anim.bbox)}" data-og-bbox-fx="${nums(anim.bboxFx)}" ` +
      `data-og-origin="${numAttr(ox)} ${numAttr(oy)}"` +
      (anim.rotation ? ` data-og-rotation="${numAttr(anim.rotation)}"` : '') +
      (spec.flipH || spec.flipV ? ` data-og-flip="${spec.flipH ? 'h' : ''}${spec.flipV ? 'v' : ''}"` : '') +
      `><g data-og-role="body">${content}</g></g>`
  }
  const pad = opts.padding ?? 0
  view = { x: view.x - pad, y: view.y - pad, w: view.w + 2 * pad, h: view.h + 2 * pad }

  const w = opts.width ?? view.w
  const h = opts.height ?? view.h
  const svg =
    `<svg xmlns="http://www.w3.org/2000/svg" ` +
    `viewBox="${numAttr(view.x)} ${numAttr(view.y)} ${numAttr(view.w)} ${numAttr(view.h)}" ` +
    `width="${numAttr(w)}" height="${numAttr(h)}">` +
    (defs.length ? `<defs>${defs.join('')}</defs>` : '') +
    content +
    `</svg>`

  return anim ? { svg, width: w, height: h, anim } : { svg, width: w, height: h }
}

function escAttr(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
}
