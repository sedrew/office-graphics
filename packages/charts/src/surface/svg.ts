/**
 * surface/svg.ts — `Surface` → SVG string.
 *
 * Deterministic output: gradients are keyed by content so the same paint reuses
 * one `<defs>` entry, ids are assigned in first-seen order. Coordinates are
 * rounded to 3 dp (`num`) so snapshots are stable across platforms.
 */
import type { Box, Pt, PathCmd } from 'core/geometry/types.js'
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
import { positiveDashArray } from 'core/shape/dash.js'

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
      const rad = (p.angle * Math.PI) / 180
      const dx = Math.cos(rad)
      const dy = Math.sin(rad)
      const x1 = num(50 - dx * 50)
      const y1 = num(50 - dy * 50)
      const x2 = num(50 + dx * 50)
      const y2 = num(50 + dy * 50)
      const stops = p.stops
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
    return `fill="${this.gradRef(p)}"`
  }

  private strokeAttr(s?: Stroke): string {
    if (!s || s.width <= 0) return ''
    let a =
      s.paint.kind === 'solid'
        ? ` stroke="${esc(s.paint.color)}"` +
          (s.paint.alpha != null ? ` stroke-opacity="${num(s.paint.alpha)}"` : '')
        : ` stroke="${this.gradRef(s.paint)}"`
    a += ` stroke-width="${num(s.width)}"`
    // never a 0-length entry: svg-to-pdfkit / pdfkit reject one (core/shape/dash.ts)
    const dash = s.dash && s.dash.length ? positiveDashArray(s.dash) : []
    if (dash.length) a += ` stroke-dasharray="${dash.map(num).join(',')}"`
    if (s.cap) a += ` stroke-linecap="${s.cap}"`
    if (s.join) a += ` stroke-linejoin="${s.join}"`
    return a
  }

  // ── primitives ───────────────────────────────────────────

  rect(b: Box, style: FillStroke & { r?: number | Corners }, meta?: DrawMeta): void {
    const r = typeof style.r === 'number' ? style.r : 0
    this.out.push(
      `<rect x="${num(b.x)}" y="${num(b.y)}" width="${num(b.w)}" height="${num(b.h)}"` +
        (r > 0 ? ` rx="${num(r)}"` : '') +
        ` ${this.fillAttr(style.fill)}${this.strokeAttr(style.stroke)}${this.metaAttr(meta)}/>`,
    )
  }

  line(a: Pt, b: Pt, stroke: Stroke, meta?: DrawMeta): void {
    this.out.push(
      `<line x1="${num(a.x)}" y1="${num(a.y)}" x2="${num(b.x)}" y2="${num(b.y)}"` +
        `${this.strokeAttr(stroke)}${this.metaAttr(meta)}/>`,
    )
  }

  polyline(pts: Pt[], stroke: Stroke, meta?: DrawMeta): void {
    const p = pts.map((q) => `${num(q.x)},${num(q.y)}`).join(' ')
    this.out.push(`<polyline points="${p}" fill="none"${this.strokeAttr(stroke)}${this.metaAttr(meta)}/>`)
  }

  polygon(pts: Pt[], style: FillStroke, meta?: DrawMeta): void {
    const p = pts.map((q) => `${num(q.x)},${num(q.y)}`).join(' ')
    this.out.push(
      `<polygon points="${p}" ${this.fillAttr(style.fill)}${this.strokeAttr(style.stroke)}${this.metaAttr(meta)}/>`,
    )
  }

  path(cmds: PathCmd[], style: FillStroke, meta?: DrawMeta): void {
    this.out.push(
      `<path d="${pathToD(cmds)}" ${this.fillAttr(style.fill)}${this.strokeAttr(style.stroke)}${this.metaAttr(meta)}/>`,
    )
  }

  circle(center: Pt, r: number, style: FillStroke, meta?: DrawMeta): void {
    this.out.push(
      `<circle cx="${num(center.x)}" cy="${num(center.y)}" r="${num(r)}"` +
        ` ${this.fillAttr(style.fill)}${this.strokeAttr(style.stroke)}${this.metaAttr(meta)}/>`,
    )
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
      const style =
        `font-family:${esc(r.fontFamily)};font-size:${num(r.fontSize)}px` +
        (r.bold ? ';font-weight:bold' : '') +
        (r.italic ? ';font-style:italic' : '')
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
