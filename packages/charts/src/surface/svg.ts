/**
 * surface/svg.ts — `Surface` → SVG string.
 *
 * Deterministic output: gradients are keyed by content so the same paint reuses
 * one `<defs>` entry, ids are assigned in first-seen order. Coordinates are
 * rounded to 3 dp (`num`) so snapshots are stable across platforms.
 */
import type { Box, Pt, PathCmd } from '@office-graphics/core/geometry/types.js'
import type {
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
  ) {}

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

  rect(b: Box, style: FillStroke & { r?: number | Corners }, meta?: DrawMeta): void {
    const r = typeof style.r === 'number' ? style.r : 0
    this.emit(`<rect x="${num(b.x)}" y="${num(b.y)}" width="${num(b.w)}" height="${num(b.h)}"` + (r > 0 ? ` rx="${num(r)}"` : ''), b, style, meta)
  }

  line(a: Pt, b: Pt, stroke: Stroke, meta?: DrawMeta): void {
    if (this.fancy(stroke)) return this.fancyStroke([['M', a.x, a.y], ['L', b.x, b.y]], stroke, meta)
    this.out.push(
      `<line x1="${num(a.x)}" y1="${num(a.y)}" x2="${num(b.x)}" y2="${num(b.y)}"` +
        `${this.strokeAttr(stroke)}${this.metaAttr(meta)}/>`,
    )
  }

  polyline(pts: Pt[], stroke: Stroke, meta?: DrawMeta): void {
    if (this.fancy(stroke) && pts.length > 1)
      return this.fancyStroke(pts.map((q, i): PathCmd => [i ? 'L' : 'M', q.x, q.y]), stroke, meta)
    const p = pts.map((q) => `${num(q.x)},${num(q.y)}`).join(' ')
    this.out.push(`<polyline points="${p}" fill="none"${this.strokeAttr(stroke)}${this.metaAttr(meta)}/>`)
  }

  polygon(pts: Pt[], style: FillStroke, meta?: DrawMeta): void {
    const p = pts.map((q) => `${num(q.x)},${num(q.y)}`).join(' ')
    const xs = pts.map((q) => q.x)
    const ys = pts.map((q) => q.y)
    const x = Math.min(...xs)
    const y = Math.min(...ys)
    this.emit(`<polygon points="${p}"`, { x, y, w: Math.max(...xs) - x, h: Math.max(...ys) - y }, style, meta)
  }

  path(cmds: PathCmd[], style: FillStroke, meta?: DrawMeta): void {
    const stem = `<path d="${pathToD(cmds)}"`
    if (this.fancy(style.stroke)) {
      if (style.fill) this.emit(stem, pathBBox(cmds), style, meta, false)
      return this.fancyStroke(cmds, style.stroke!, style.fill ? undefined : meta)
    }
    this.emit(stem, style.fill && style.fill.kind !== 'solid' ? pathBBox(cmds) : { x: 0, y: 0, w: 0, h: 0 }, style, meta)
  }

  circle(center: Pt, r: number, style: FillStroke, meta?: DrawMeta): void {
    this.emit(`<circle cx="${num(center.x)}" cy="${num(center.y)}" r="${num(r)}"`, { x: center.x - r, y: center.y - r, w: 2 * r, h: 2 * r }, style, meta)
  }

  // ── grouping ─────────────────────────────────────────────

  group(t: Transform, fn: () => void): void {
    const parts: string[] = []
    if (t.translate) parts.push(`translate(${num(t.translate.x)} ${num(t.translate.y)})`)
    if (t.rotate) {
      parts.push(
        t.pivot
          ? `rotate(${num(t.rotate)} ${num(t.pivot.x)} ${num(t.pivot.y)})`
          : `rotate(${num(t.rotate)})`,
      )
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
    return (
      `<svg xmlns="http://www.w3.org/2000/svg" width="${num(this.width)}" height="${num(this.height)}" ` +
      `viewBox="0 0 ${num(this.width)} ${num(this.height)}">${defs}${this.out.join('')}</svg>`
    )
  }
}
