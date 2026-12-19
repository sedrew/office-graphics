/**
 * surface/svg.ts — `Surface` → SVG string.
 *
 * Deterministic output: gradients are keyed by content so the same paint reuses
 * one `<defs>` entry, ids are assigned in first-seen order. Coordinates are
 * rounded to 3 dp (`num`) so snapshots are stable across platforms.
 */
import type { Box, Pt, PathCmd } from '@office-graphics/core/geometry/types.js'
import type {
  AnimHints,
  AnimRole,
  AnimScope,
  Corners,
  DrawMeta,
  FillStroke,
  LayerName,
  Paint,
  Stroke,
  Surface,
  TextLayout,
  Transform,
} from './types.js'
import { num, pathToD } from './path.js'
import { svgDashArray, compoundStrokes, lineEndGeometry, pathEnds, trimPathEnds } from '@office-graphics/core/shape/index.js'
import { officeGradientStops } from '@office-graphics/core/color/index.js'
import { pathBBox } from '@office-graphics/core/path/ops.js'
import { paintColor } from './types.js'
import { linearPaint, pathPaint, patternPaint, picturePaint, type PaintOut } from './paint-svg.js'

/** One animation group of an animatable render, in document order (`renderChartSVG(…).groups`). */
export interface AnimGroup {
  /** `chart` = the root, `series` = a series container, else the scope's role. */
  role: 'chart' | 'series' | AnimRole
  series?: number
  category?: number
  /** `background` part, or the layer (`marks` / `data-labels`). */
  part?: string
  /** The painted extent, pt: `[x, y, w, h]` (stroke half-widths included, clipped). `null` = nothing painted. */
  bbox: [number, number, number, number] | null
  hints?: AnimHints
}

/** `[x0, y0, x1, y1]`. */
type BB = [number, number, number, number]
/** `[a, b, c, d, e, f]`: x' = a·x + c·y + e, y' = b·x + d·y + f. */
type Mat = [number, number, number, number, number, number]

interface Frame {
  bbox: BB | null
  /** The series container open at this level (contiguous scopes of one series share it). */
  open: { series: number; at: number; group: AnimGroup; bbox: BB | null } | null
}

const BACKGROUND_LAYERS = new Set<LayerName>(['plot-frame', 'gridlines', 'value-axis', 'category-axis', 'value-axis-2', 'legend', 'title', 'radar-grid'])

function union(a: BB | null, b: BB | null): BB | null {
  if (!a) return b
  if (!b) return a
  return [Math.min(a[0], b[0]), Math.min(a[1], b[1]), Math.max(a[2], b[2]), Math.max(a[3], b[3])]
}

function ptsBB(pts: readonly Pt[], pad = 0): BB | null {
  if (!pts.length) return null
  let x0 = Infinity
  let y0 = Infinity
  let x1 = -Infinity
  let y1 = -Infinity
  for (const p of pts) {
    x0 = Math.min(x0, p.x)
    y0 = Math.min(y0, p.y)
    x1 = Math.max(x1, p.x)
    y1 = Math.max(y1, p.y)
  }
  return [x0 - pad, y0 - pad, x1 + pad, y1 + pad]
}

function corners(b: BB): Pt[] {
  return [
    { x: b[0], y: b[1] },
    { x: b[2], y: b[1] },
    { x: b[2], y: b[3] },
    { x: b[0], y: b[3] },
  ]
}

function apply(m: Mat, p: Pt): Pt {
  return { x: m[0] * p.x + m[2] * p.y + m[4], y: m[1] * p.x + m[3] * p.y + m[5] }
}

function mul(m: Mat, n: Mat): Mat {
  return [
    m[0] * n[0] + m[2] * n[1],
    m[1] * n[0] + m[3] * n[1],
    m[0] * n[2] + m[2] * n[3],
    m[1] * n[2] + m[3] * n[3],
    m[0] * n[4] + m[2] * n[5] + m[4],
    m[1] * n[4] + m[3] * n[5] + m[5],
  ]
}

function rotation(deg: number, pivot?: Pt): Mat {
  const r = (deg * Math.PI) / 180
  const c = Math.cos(r)
  const s = Math.sin(r)
  const px = pivot?.x ?? 0
  const py = pivot?.y ?? 0
  return [c, s, -s, c, px - c * px + s * py, py - s * px - c * py]
}

function esc(s: string): string {
  return s
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
}

export class SvgSurface implements Surface {
  private out: string[] = []
  private defs: string[] = []
  private gradIds = new Map<string, string>()
  private idc = 0

  private idSeen = new Map<string, number>()

  constructor(
    readonly width: number,
    readonly height: number,
    /** Emit `<g data-layer>` + `id`/`data-*` from `meta`. Off = identical output, no overhead. */
    readonly debug = false,
    /** Emit `data-og-*` animation groups (`scope`). Off = identical output, no overhead. */
    readonly animatable = false,
  ) {
    if (animatable) {
      this.groups.push(this.root)
      // a method only an animatable surface has: painters skip scoping otherwise
      this.scope = this.animScope
    }
  }

  // ── animation groups ─────────────────────────────────────

  /** The animation groups, document order (animatable only). */
  readonly groups: AnimGroup[] = []
  private readonly root: AnimGroup = { role: 'chart', bbox: null }
  private frames: Frame[] = [{ bbox: null, open: null }]
  private mats: Mat[] = []
  private clips: (BB | null)[] = []

  scope?: (s: AnimScope, fn: () => void) => void

  private get top(): Frame {
    return this.frames[this.frames.length - 1]
  }

  private ogAttrs(g: AnimGroup): string {
    let a = ` data-og-role="${g.role}"`
    if (g.series != null) a += ` data-series="${g.series}"`
    if (g.category != null) a += ` data-category="${g.category}"`
    if (g.part) a += ` data-og-part="${esc(g.part)}"`
    if (g.bbox) a += ` data-og-bbox="${g.bbox.map(num).join(' ')}"`
    const h = g.hints
    if (h) {
      if (h.base) a += ` data-og-base="${num(h.base.x)} ${num(h.base.y)}"`
      if (h.grow) a += ` data-og-grow="${h.grow}"`
      if (h.length != null) a += ` data-og-length="${num(h.length)}"`
      if (h.lengths) a += ` data-og-lengths="${h.lengths.map(([c, l]) => `${c}:${num(l)}`).join(' ')}"`
      if (h.xs) a += ` data-og-xs="${h.xs.map(([c, x]) => `${c}:${num(x)}`).join(' ')}"`
      if (h.center) a += ` data-og-center="${num(h.center.x)} ${num(h.center.y)}"`
      if (h.angles) a += ` data-og-angles="${h.angles.map(num).join(' ')}"`
      if (h.radius) a += ` data-og-radius="${h.radius.map(num).join(' ')}"`
    }
    return a
  }

  private static box(b: BB | null): AnimGroup['bbox'] {
    return b ? [b[0], b[1], b[2] - b[0], b[3] - b[1]] : null
  }

  /** A leaf's painted extent (local coords) → the current frame; closes an open series container first. */
  private leaf(pts: readonly Pt[], pad = 0): void {
    if (!this.animatable) return
    const f = this.top
    this.closeSeries(f)
    const m = this.mats[this.mats.length - 1]
    let b = ptsBB(pts, pad)
    if (b && m) b = ptsBB(corners(b).map((p) => apply(m, p)))
    const clip = this.clips[this.clips.length - 1]
    if (b && clip) {
      b = [Math.max(b[0], clip[0]), Math.max(b[1], clip[1]), Math.min(b[2], clip[2]), Math.min(b[3], clip[3])]
      if (b[2] < b[0] || b[3] < b[1]) b = null
    }
    f.bbox = union(f.bbox, b)
  }

  private pushFrame(): void {
    this.frames.push({ bbox: null, open: null })
  }

  /** Pop a frame: close its container, hand its extent up (to the parent's open container too). */
  private popFrame(): BB | null {
    const f = this.frames.pop()!
    this.closeSeries(f)
    const p = this.top
    p.bbox = union(p.bbox, f.bbox)
    if (p.open) p.open.bbox = union(p.open.bbox, f.bbox)
    return f.bbox
  }

  private dropGroup(g: AnimGroup): void {
    const i = this.groups.lastIndexOf(g)
    if (i >= 0) this.groups.splice(i, 1)
  }

  private closeSeries(f: Frame): void {
    const o = f.open
    if (!o) return
    f.open = null
    if (this.out.length === o.at + 1) {
      this.out.pop()
      this.dropGroup(o.group)
      return
    }
    o.group.bbox = SvgSurface.box(o.bbox)
    this.out[o.at] = `<g${this.ogAttrs(o.group)}>`
    this.out.push('</g>')
  }

  private animScope(s: AnimScope, fn: () => void): void {
    const f = this.top
    if (s.series != null) {
      if (f.open?.series !== s.series) {
        this.closeSeries(f)
        const group: AnimGroup = { role: 'series', series: s.series, bbox: null }
        this.groups.push(group)
        f.open = { series: s.series, at: this.out.length, group, bbox: null }
        this.out.push('')
      }
    } else this.closeSeries(f)
    const g: AnimGroup = { role: s.role, bbox: null }
    if (s.series != null) g.series = s.series
    if (s.category != null) g.category = s.category
    if (s.part) g.part = s.part
    if (s.hints) g.hints = s.hints
    this.groups.push(g)
    const at = this.out.length
    this.out.push('')
    this.pushFrame()
    fn()
    const b = this.popFrame()
    if (this.out.length === at + 1) {
      this.out.pop()
      this.dropGroup(g)
      return
    }
    g.bbox = SvgSurface.box(b)
    this.out[at] = `<g${this.ogAttrs(g)}>`
    this.out.push('</g>')
  }

  /** A structural `<g>` (layer / transform / clip) in an animatable surface: close the open container, own frame. */
  private structural(open: string, fn: () => void, record?: AnimGroup): void {
    this.closeSeries(this.top)
    const at = this.out.length
    this.out.push(open)
    this.pushFrame()
    fn()
    const b = this.popFrame()
    if (record) {
      record.bbox = SvgSurface.box(b)
      this.out[at] = open.replace(/^<g/, `<g${this.ogAttrs(record)}`)
    }
    this.out.push('</g>')
  }

  // ── paint plumbing ───────────────────────────────────────

  /** `id="..." data-role="..." data-*="..."` for a leaf, debug only. */
  private metaAttr(m?: DrawMeta): string {
    if (!this.debug || !m) return ''
    const parts = [
      m.role,
      m.axis,
      m.series != null ? `s${m.series}` : '',
      m.category != null ? `c${m.category}` : '',
      m.tick != null ? `t${m.tick}` : '',
      m.level != null ? `l${m.level}` : '',
      m.entry != null ? `e${m.entry}` : '',
    ].filter(Boolean)
    let id = parts.join('-')
    const n = (this.idSeen.get(id) ?? 0) + 1
    this.idSeen.set(id, n)
    if (n > 1) id += `-${n}`
    let a = ` id="${id}" data-role="${m.role}"`
    if (m.axis) a += ` data-axis="${m.axis}"`
    if (m.series != null) a += ` data-series="${m.series}"`
    if (m.category != null) a += ` data-category="${m.category}"`
    if (m.tick != null) a += ` data-tick="${m.tick}"`
    if (m.level != null) a += ` data-level="${m.level}"`
    if (m.entry != null) a += ` data-entry="${m.entry}"`
    if (m.calc) for (const [k, v] of Object.entries(m.calc)) a += ` data-calc-${k}="${esc(String(v))}"`
    return a
  }

  layer(name: LayerName, fn: () => void): void {
    if (this.animatable) {
      const open = this.debug ? `<g data-layer="${name}">` : '<g>'
      if (BACKGROUND_LAYERS.has(name)) {
        const g: AnimGroup = { role: 'background', part: name, bbox: null }
        this.groups.push(g)
        return this.structural(open, fn, g)
      }
      // marks / data labels: a plain container of series groups
      return this.structural(open.replace(/^<g/, `<g data-og-layer="${name}"`), fn)
    }
    if (!this.debug) {
      fn()
      return
    }
    this.out.push(`<g data-layer="${name}">`)
    fn()
    this.out.push('</g>')
  }

  private gradRef(p: Extract<Paint, { kind: 'linear' }>): string {
    const key = JSON.stringify(p)
    let id = this.gradIds.get(key)
    if (!id) {
      id = `g${this.idc++}`
      this.gradIds.set(key, id)
      // laid out in the box's unit square: corner to corner at 45° (`a:lin/@scaled`)
      const rad = (p.angle * Math.PI) / 180
      const half = ((Math.abs(Math.cos(rad)) + Math.abs(Math.sin(rad))) / 2) * 100
      const dx = Math.cos(rad) * half
      const dy = Math.sin(rad) * half
      const x1 = num(50 - dx)
      const y1 = num(50 - dy)
      const x2 = num(50 + dx)
      const y2 = num(50 + dy)
      // two stops at 0 / 100 %: PowerPoint blends in linear RGB (sampled into sRGB stops)
      const stops = officeGradientStops(p.stops)
        .map(
          (s) =>
            `<stop offset="${num(s.offset * 100)}%" stop-color="${esc(s.color)}"` +
            (s.alpha != null ? ` stop-opacity="${num(s.alpha)}"` : '') +
            '/>',
        )
        .join('')
      this.defs.push(
        `<linearGradient id="${id}" x1="${x1}%" y1="${y1}%" x2="${x2}%" y2="${y2}%">${stops}</linearGradient>`,
      )
    }
    return `url(#${id})`
  }

  private fillAttr(p?: Paint): string {
    if (!p) return 'fill="none"'
    if (p.kind === 'solid') {
      return `fill="${esc(p.color)}"` + (p.alpha != null ? ` fill-opacity="${num(p.alpha)}"` : '')
    }
    if (p.kind === 'linear') return `fill="${this.gradRef(p)}"`
    // box-dependent paints without a box (arrow heads): the representative colour
    return `fill="${esc(paintColor(p, '#808080'))}"`
  }

  /** The fill of an element with a known box + geometry (`shape`: its tag without paint). */
  private fillOf(p: Paint | undefined, box: Box, shape: string): PaintOut {
    if (!p || p.kind === 'solid' || (p.kind === 'linear' && p.scaled !== false && !p.tile)) return { attr: this.fillAttr(p) }
    const env = { box, shape, id: () => `g${this.idc++}`, defs: this.defs }
    if (p.kind === 'linear') return linearPaint(p, env)
    if (p.kind === 'path') return pathPaint(p, env)
    if (p.kind === 'pattern') return patternPaint(p, env)
    return picturePaint(p, env)
  }

  /** `<tag geometry …paint stroke meta/>`, a clipped layer first when the paint needs one. */
  private emit(stem: string, box: Box, style: FillStroke, meta?: DrawMeta, stroke = true): void {
    const f = this.fillOf(style.fill, box, `${stem}/>`)
    if (f.under) this.out.push(f.under)
    this.out.push(`${stem} ${f.attr}${stroke ? this.strokeAttr(style.stroke) : ''}${this.metaAttr(meta)}/>`)
  }

  private strokeAttr(s?: Stroke, width?: number): string {
    if (!s || s.width <= 0) return ''
    let a =
      s.paint.kind === 'solid'
        ? ` stroke="${esc(s.paint.color)}"` +
          (s.paint.alpha != null ? ` stroke-opacity="${num(s.paint.alpha)}"` : '')
        : s.paint.kind === 'linear'
          ? ` stroke="${this.gradRef(s.paint)}"`
          : ` stroke="${esc(paintColor(s.paint, '#000000'))}"`
    a += ` stroke-width="${num(width ?? s.width)}"`
    // DrawingML dashes include their caps; SVG adds them on top
    const dash = s.dash?.length ? svgDashArray(s.dash, width ?? s.width, s.cap) : []
    if (dash.length) a += ` stroke-dasharray="${dash.map(num).join(',')}"`
    if (s.cap) a += ` stroke-linecap="${s.cap}"`
    if (s.join) a += ` stroke-linejoin="${s.join}"`
    if (s.miterLimit != null) a += ` stroke-miterlimit="${num(Math.max(1, s.miterLimit))}"`
    return a
  }

  /** A stroke that is more than one SVG stroke: compound bands and / or arrow ends. */
  private fancy(s?: Stroke): boolean {
    return !!s && s.width > 0 && ((!!s.compound && s.compound !== 'sng') || (!!s.head && s.head.type !== 'none') || (!!s.tail && s.tail.type !== 'none'))
  }

  /** Compound bands of the (arrow-trimmed) path + the arrow heads. */
  private fancyStroke(cmds: PathCmd[], s: Stroke, meta?: DrawMeta): void {
    let path = cmds
    const heads: string[] = []
    const ends = pathEnds(cmds)
    const solid = s.paint.kind === 'solid' ? this.fillAttr(s.paint) : this.fillAttr(s.paint)
    if (ends) {
      let a = 0
      let b = 0
      for (const [end, at, isHead] of [[s.head, ends.start, true], [s.tail, ends.end, false]] as const) {
        if (!end || end.type === 'none') continue
        const g = lineEndGeometry(end, s.width, at.p, at.dir)
        if (!g) continue
        if (isHead) a = g.setback
        else b = g.setback
        if (g.fill) heads.push(`<path d="${pathToD(g.fill)}" ${solid}/>`)
        if (g.stroke)
          heads.push(`<path d="${pathToD(g.stroke.cmds)}" fill="none"${this.strokeAttr({ ...s, dash: undefined, cap: 'round', join: 'miter' }, g.stroke.width)}/>`)
      }
      if (a || b) path = trimPathEnds(cmds, a, b)
    }
    const bands = compoundStrokes(path, s.width, s.compound ?? 'sng')
    this.out.push(
      `<g${this.metaAttr(meta)}>` +
        bands.map((bd) => `<path d="${pathToD(bd.cmds)}" fill="none"${this.strokeAttr(s, bd.width)}/>`).join('') +
        heads.join('') +
        '</g>',
    )
  }

  // ── primitives ───────────────────────────────────────────

  /** Half the stroke width a leaf paints past its geometry. */
  private static pad(st?: Stroke): number {
    return st && st.width > 0 ? st.width / 2 : 0
  }

  rect(b: Box, style: FillStroke & { r?: number | Corners }, meta?: DrawMeta): void {
    if (this.animatable) this.leaf([{ x: b.x, y: b.y }, { x: b.x + b.w, y: b.y + b.h }], SvgSurface.pad(style.stroke))
    const r = typeof style.r === 'number' ? style.r : 0
    this.emit(`<rect x="${num(b.x)}" y="${num(b.y)}" width="${num(b.w)}" height="${num(b.h)}"` + (r > 0 ? ` rx="${num(r)}"` : ''), b, style, meta)
  }

  line(a: Pt, b: Pt, stroke: Stroke, meta?: DrawMeta): void {
    if (this.animatable) this.leaf([a, b], SvgSurface.pad(stroke))
    if (this.fancy(stroke)) return this.fancyStroke([['M', a.x, a.y], ['L', b.x, b.y]], stroke, meta)
    this.out.push(
      `<line x1="${num(a.x)}" y1="${num(a.y)}" x2="${num(b.x)}" y2="${num(b.y)}"` +
        `${this.strokeAttr(stroke)}${this.metaAttr(meta)}/>`,
    )
  }

  polyline(pts: Pt[], stroke: Stroke, meta?: DrawMeta): void {
    if (this.animatable) this.leaf(pts, SvgSurface.pad(stroke))
    if (this.fancy(stroke) && pts.length > 1)
      return this.fancyStroke(pts.map((q, i): PathCmd => [i ? 'L' : 'M', q.x, q.y]), stroke, meta)
    const p = pts.map((q) => `${num(q.x)},${num(q.y)}`).join(' ')
    this.out.push(`<polyline points="${p}" fill="none"${this.strokeAttr(stroke)}${this.metaAttr(meta)}/>`)
  }

  polygon(pts: Pt[], style: FillStroke, meta?: DrawMeta): void {
    if (this.animatable) this.leaf(pts, SvgSurface.pad(style.stroke))
    const p = pts.map((q) => `${num(q.x)},${num(q.y)}`).join(' ')
    const xs = pts.map((q) => q.x)
    const ys = pts.map((q) => q.y)
    const x = Math.min(...xs)
    const y = Math.min(...ys)
    this.emit(`<polygon points="${p}"`, { x, y, w: Math.max(...xs) - x, h: Math.max(...ys) - y }, style, meta)
  }

  path(cmds: PathCmd[], style: FillStroke, meta?: DrawMeta): void {
    if (this.animatable) {
      const b = pathBBox(cmds)
      this.leaf([{ x: b.x, y: b.y }, { x: b.x + b.w, y: b.y + b.h }], SvgSurface.pad(style.stroke))
    }
    const stem = `<path d="${pathToD(cmds)}"`
    if (this.fancy(style.stroke)) {
      if (style.fill) this.emit(stem, pathBBox(cmds), style, meta, false)
      return this.fancyStroke(cmds, style.stroke!, style.fill ? undefined : meta)
    }
    this.emit(stem, style.fill && style.fill.kind !== 'solid' ? pathBBox(cmds) : { x: 0, y: 0, w: 0, h: 0 }, style, meta)
  }

  circle(center: Pt, r: number, style: FillStroke, meta?: DrawMeta): void {
    if (this.animatable) this.leaf([{ x: center.x - r, y: center.y - r }, { x: center.x + r, y: center.y + r }], SvgSurface.pad(style.stroke))
    this.emit(`<circle cx="${num(center.x)}" cy="${num(center.y)}" r="${num(r)}"`, { x: center.x - r, y: center.y - r, w: 2 * r, h: 2 * r }, style, meta)
  }

  // ── grouping ─────────────────────────────────────────────

  group(t: Transform, fn: () => void): void {
    const parts: string[] = []
    let m: Mat = this.mats[this.mats.length - 1] ?? [1, 0, 0, 1, 0, 0]
    if (t.translate) parts.push(`translate(${num(t.translate.x)} ${num(t.translate.y)})`)
    if (t.translate) m = mul(m, [1, 0, 0, 1, t.translate.x, t.translate.y])
    if (t.rotate) m = mul(m, rotation(t.rotate, t.pivot))
    if (t.rotate) {
      parts.push(
        t.pivot
          ? `rotate(${num(t.rotate)} ${num(t.pivot.x)} ${num(t.pivot.y)})`
          : `rotate(${num(t.rotate)})`,
      )
    }
    if (this.animatable) {
      this.mats.push(m)
      this.structural(`<g transform="${parts.join(' ')}">`, fn)
      this.mats.pop()
      return
    }
    this.out.push(`<g transform="${parts.join(' ')}">`)
    fn()
    this.out.push('</g>')
  }

  clipRect(b: Box, fn: () => void): void {
    const id = `c${this.idc++}`
    this.defs.push(
      `<clipPath id="${id}"><rect x="${num(b.x)}" y="${num(b.y)}" width="${num(b.w)}" height="${num(b.h)}"/></clipPath>`,
    )
    if (this.animatable) {
      const m = this.mats[this.mats.length - 1]
      let c = ptsBB([{ x: b.x, y: b.y }, { x: b.x + b.w, y: b.y + b.h }])!
      if (m) c = ptsBB(corners(c).map((p) => apply(m, p)))!
      const outer = this.clips[this.clips.length - 1]
      if (outer) c = [Math.max(c[0], outer[0]), Math.max(c[1], outer[1]), Math.min(c[2], outer[2]), Math.min(c[3], outer[3])]
      this.clips.push(c)
      this.structural(`<g clip-path="url(#${id})">`, fn)
      this.clips.pop()
      return
    }
    this.out.push(`<g clip-path="url(#${id})">`)
    fn()
    this.out.push('</g>')
  }

  text(
    layout: TextLayout,
    at: Pt,
    opts?: { rotate?: number; opacity?: number },
    meta?: DrawMeta,
  ): void {
    if (this.animatable) {
      const w = layout.box.w
      const h = layout.box.h
      const m = mul(mul(this.mats[this.mats.length - 1] ?? [1, 0, 0, 1, 0, 0], [1, 0, 0, 1, at.x, at.y]), rotation(opts?.rotate ?? 0))
      this.mats.push(m)
      this.leaf([{ x: 0, y: 0 }, { x: w, y: h }])
      this.mats.pop()
    }
    const tf =
      opts?.rotate != null
        ? `translate(${num(at.x)} ${num(at.y)}) rotate(${num(opts.rotate)})`
        : `translate(${num(at.x)} ${num(at.y)})`
    this.out.push(`<g transform="${tf}"${this.metaAttr(meta)}>`)
    for (const sp of layout.spans) {
      const r = sp.run
      const deco = [r.underline ? 'underline' : '', r.strike ? 'line-through' : ''].filter(Boolean).join(' ')
      const style =
        `font-family:${esc(r.fontFamily)};font-size:${num(r.fontSize)}px` +
        (r.bold ? ';font-weight:bold' : '') +
        (r.italic ? ';font-style:italic' : '') +
        (r.spacing ? `;letter-spacing:${num(r.spacing)}px` : '') +
        (deco ? `;text-decoration:${deco}` : '')
      this.out.push(
        `<text x="${num(sp.x)}" y="${num(sp.y)}" style="${style}" fill="${esc(r.color)}"` +
          (opts?.opacity != null ? ` fill-opacity="${num(opts.opacity)}"` : '') +
          `>${esc(r.text)}</text>`,
      )
    }
    this.out.push('</g>')
  }

  // ── output ───────────────────────────────────────────────

  toString(): string {
    const defs = this.defs.length ? `<defs>${this.defs.join('')}</defs>` : ''
    let body = this.out.join('')
    if (this.animatable) {
      this.closeSeries(this.frames[0])
      body = this.out.join('')
      this.root.bbox = [0, 0, this.width, this.height]
      body = `<g${this.ogAttrs(this.root)}>${body}</g>`
    }
    return (
      `<svg xmlns="http://www.w3.org/2000/svg" width="${num(this.width)}" height="${num(this.height)}" ` +
      `viewBox="0 0 ${num(this.width)} ${num(this.height)}">${defs}${body}</svg>`
    )
  }
}
