/**
 * surface/paint-svg.ts — the paints that need the element's box: path
 * gradients, a linear gradient at its true angle or on a `tileRect`, preset
 * patterns and pictures. Geometry from `core/shape/fill` (measured on
 * PowerPoint — see there). A paint is an attribute (`attr`) or a layer drawn
 * under the element, clipped to it (`under`; the element is then unfilled).
 */
import type { Box, Pt } from '@office-graphics/core/geometry/types.js'
import {
  circleGradient,
  rectGradient,
  shapeGradientSteps,
  linearGradientLine,
  tileLayout,
  PRESET_PATTERNS,
  PATTERN_PIXEL,
  type FillToRect,
} from '@office-graphics/core/shape/index.js'
import { officeGradientStops, pathGradientStops } from '@office-graphics/core/color/index.js'
import type { GradientStop, LinearGradientPaint, PathGradientPaint, PatternPaint, PicturePaint } from './types.js'
import { num } from './path.js'

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;')

export interface PaintEnv {
  /** The element's bounding box. */
  box: Box
  /** The element's geometry as a self-closing tag without paint (`<rect …/>`), for the clip and `shape` copies. */
  shape: string
  id: () => string
  defs: string[]
}

export interface PaintOut {
  attr: string
  under?: string
}

export function stopsXml(stops: GradientStop[], path = false): string {
  return (path ? pathGradientStops(stops) : officeGradientStops(stops))
    .map((s) => `<stop offset="${num(s.offset * 100)}%" stop-color="${esc(s.color)}"${s.alpha != null ? ` stop-opacity="${num(s.alpha)}"` : ''}/>`)
    .join('')
}

/** sRGB between the (sampled) stops at `t`. */
function colorAt(stops: GradientStop[], t: number): { color: string; alpha: number } {
  const s = [...pathGradientStops(stops)].sort((a, b) => a.offset - b.offset)
  const rgb = (h: string) => [1, 3, 5].map((i) => parseInt(h.replace('#', '').padEnd(7, '0').slice(i - 1, i + 1), 16))
  if (!s.length) return { color: '#000000', alpha: 1 }
  let i = s.findIndex((x) => x.offset >= t)
  if (i <= 0) {
    const z = s[i === 0 ? 0 : s.length - 1]
    return { color: z.color, alpha: z.alpha ?? 1 }
  }
  const a = s[i - 1]
  const b = s[i]
  const u = b.offset > a.offset ? (t - a.offset) / (b.offset - a.offset) : 1
  const ca = rgb(a.color)
  const cb = rgb(b.color)
  const hex = '#' + ca.map((v, k) => Math.round(v + (cb[k] - v) * u).toString(16).padStart(2, '0')).join('')
  return { color: hex, alpha: (a.alpha ?? 1) + ((b.alpha ?? 1) - (a.alpha ?? 1)) * u }
}

const clipped = (env: PaintEnv, layer: string): string => {
  const id = env.id()
  env.defs.push(`<clipPath id="${id}">${env.shape}</clipPath>`)
  return `<g clip-path="url(#${id})">${layer}</g>`
}

export function linearPaint(p: LinearGradientPaint, env: PaintEnv): PaintOut {
  const L = linearGradientLine(env.box, p.angle, p.scaled !== false, p.tile)
  const id = env.id()
  const tf = L.transform ? ` gradientTransform="matrix(${L.transform.map(num).join(' ')})"` : ''
  env.defs.push(
    `<linearGradient id="${id}" gradientUnits="userSpaceOnUse" x1="${num(L.x1)}" y1="${num(L.y1)}" x2="${num(L.x2)}" y2="${num(L.y2)}"` +
      `${p.tile ? ' spreadMethod="reflect"' : ''}${tf}>${stopsXml(p.stops)}</linearGradient>`,
  )
  return { attr: `fill="url(#${id})"` }
}

export function pathPaint(p: PathGradientPaint, env: PaintEnv): PaintOut {
  const box = env.box
  if (p.path === 'circle') {
    const g = circleGradient(box, p.focus)
    const id = env.id()
    env.defs.push(
      `<radialGradient id="${id}" gradientUnits="userSpaceOnUse" cx="${num(g.cx)}" cy="${num(g.cy)}" r="${num(g.r)}" fx="${num(g.fx)}" fy="${num(g.fy)}">${stopsXml(p.stops, true)}</radialGradient>`,
    )
    return { attr: `fill="url(#${id})"` }
  }
  if (p.path === 'rect') {
    const g = rectGradient(box, p.focus)
    const first = colorAt(p.stops, 0)
    let layer = `<rect x="${num(g.focus.x)}" y="${num(g.focus.y)}" width="${num(g.focus.w)}" height="${num(g.focus.h)}" fill="${first.color}"${first.alpha < 1 ? ` fill-opacity="${num(first.alpha)}"` : ''}/>`
    for (const r of g.regions) {
      if (Math.hypot(r.to.x - r.from.x, r.to.y - r.from.y) < 1e-6) continue
      const [p0, p1, q1, q0] = r.poly
      const far = (a: Pt, q: Pt) => `${num(q.x + (a.x - q.x) * 4)},${num(q.y + (a.y - q.y) * 4)}`
      const id = env.id()
      env.defs.push(`<linearGradient id="${id}" gradientUnits="userSpaceOnUse" x1="${num(r.from.x)}" y1="${num(r.from.y)}" x2="${num(r.to.x)}" y2="${num(r.to.y)}">${stopsXml(p.stops, true)}</linearGradient>`)
      layer += `<polygon points="${far(p0, q0)} ${far(p1, q1)} ${num(q1.x)},${num(q1.y)} ${num(q0.x)},${num(q0.y)}" fill="url(#${id})"/>`
    }
    return { attr: 'fill="none"', under: clipped(env, layer) }
  }
  const g = circleGradient(box, p.focus)
  const layer = shapeGradientSteps(64)
    .map((s) => {
      const k = colorAt(p.stops, s.t)
      const tf = `translate(${num(g.fx)} ${num(g.fy)}) scale(${num(s.scale)}) translate(${num(-g.fx)} ${num(-g.fy)})`
      return env.shape.replace(/\/>$/, ` transform="${tf}" fill="${k.color}"${k.alpha < 1 ? ` fill-opacity="${num(k.alpha)}"` : ''}/>`)
    })
    .join('')
  return { attr: 'fill="none"', under: clipped(env, layer) }
}

export function patternPaint(p: PatternPaint, env: PaintEnv): PaintOut {
  const id = env.id()
  const bits = PRESET_PATTERNS[p.preset as keyof typeof PRESET_PATTERNS] ?? PRESET_PATTERNS.pct50
  const s = 8 * PATTERN_PIXEL
  let rects = ''
  bits.forEach((row, y) => {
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
  env.defs.push(`<pattern id="${id}" patternUnits="userSpaceOnUse" width="${s}" height="${s}"><rect width="${s}" height="${s}" fill="${esc(p.bg)}"/><g fill="${esc(p.fg)}">${rects}</g></pattern>`)
  return { attr: `fill="url(#${id})"` }
}

const NONE: FillToRect = { l: 0, t: 0, r: 0, b: 0 }

function placed(src: string, r: Box, crop: FillToRect = NONE): string {
  const fw = r.w / Math.max(1e-6, 1 - crop.l - crop.r)
  const fh = r.h / Math.max(1e-6, 1 - crop.t - crop.b)
  return `<image href="${esc(src)}" x="${num(r.x - crop.l * fw)}" y="${num(r.y - crop.t * fh)}" width="${num(fw)}" height="${num(fh)}" preserveAspectRatio="none"/>`
}

const isCropped = (c?: FillToRect) => !!c && (c.l !== 0 || c.t !== 0 || c.r !== 0 || c.b !== 0)

export function picturePaint(p: PicturePaint, env: PaintEnv): PaintOut {
  const box = env.box
  if (p.tile) {
    const t = tileLayout(box, p.size ?? { w: box.w, h: box.h }, p.tile)
    const flip = p.tile.flip ?? 'none'
    const fx = flip === 'x' || flip === 'xy'
    const fy = flip === 'y' || flip === 'xy'
    let cellClip = ''
    if (isCropped(p.crop)) {
      const cid = env.id()
      env.defs.push(`<clipPath id="${cid}"><rect width="${num(t.w)}" height="${num(t.h)}"/></clipPath>`)
      cellClip = cid
    }
    const cell = (i: number, j: number) => {
      const img = placed(p.src, { x: 0, y: 0, w: t.w, h: t.h }, p.crop)
      const m = i || j ? ` transform="translate(${num(i ? 2 * t.w : 0)} ${num(j ? 2 * t.h : 0)}) scale(${i ? -1 : 1} ${j ? -1 : 1})"` : ''
      return `<g${m}>${cellClip ? `<g clip-path="url(#${cellClip})">${img}</g>` : img}</g>`
    }
    const body = cell(0, 0) + (fx ? cell(1, 0) : '') + (fy ? cell(0, 1) : '') + (fx && fy ? cell(1, 1) : '')
    const id = env.id()
    env.defs.push(`<pattern id="${id}" patternUnits="userSpaceOnUse" x="${num(t.x)}" y="${num(t.y)}" width="${num(t.w * (fx ? 2 : 1))}" height="${num(t.h * (fy ? 2 : 1))}">${body}</pattern>`)
    return { attr: `fill="url(#${id})"` }
  }
  const s = p.stretch ?? NONE
  const r = { x: box.x + box.w * s.l, y: box.y + box.h * s.t, w: box.w * (1 - s.l - s.r), h: box.h * (1 - s.t - s.b) }
  let img = placed(p.src, r, p.crop)
  if (isCropped(p.crop)) {
    const cid = env.id()
    env.defs.push(`<clipPath id="${cid}"><rect x="${num(r.x)}" y="${num(r.y)}" width="${num(r.w)}" height="${num(r.h)}"/></clipPath>`)
    img = `<g clip-path="url(#${cid})">${img}</g>`
  }
  return { attr: 'fill="none"', under: clipped(env, img) }
}
