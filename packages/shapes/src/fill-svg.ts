/**
 * fill-svg.ts — the `EG_FillProperties` that are more than a paint server:
 * path gradients (`circle` / `rect` / `shape`), linear options (`scaled`,
 * `tileRect`, `rotWithShape`) and picture fills with their `a:blip` effects
 * as an SVG `<filter>`. Geometry comes from `core/shape/fill`.
 *
 * A fill is either an attribute on the shape's `<path>` (`attr`) or a layer
 * of elements clipped to the outline (`layer`) — the shape is then drawn with
 * `fill="none"` on top of it.
 *
 * Effects that are per-pixel HSL math (`hsl`, `tint`) become the affine colour
 * matrix closest to the exact formula (`fitColorMatrix`) — approximations.
 * `blur` is a Gaussian blur of `rad` (PowerPoint 16.93 draws nothing for it).
 */
import type { Box, Pt } from '@office-graphics/core/geometry/types.js'
import {
  circleGradient,
  rectGradient,
  shapeGradientSteps,
  linearGradientLine,
  tileLayout,
  grayWeights,
  lumTransfer,
  tintPixel,
  hslPixel,
  fitColorMatrix,
  type FillToRect,
} from '@office-graphics/core/shape/index.js'
import { officeGradientStops, pathGradientStops } from '@office-graphics/core/color/index.js'
import type { BlipEffect, LinearGradientFill, PathGradientFill, PictureFill } from './spec.js'

type Stops = LinearGradientFill['stops']

const n = (v: number) => (Object.is(Math.round(v * 1000) / 1000, -0) ? '0' : String(Math.round(v * 1000) / 1000))
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;')
const pts = (p: Pt[]) => p.map((q) => `${n(q.x)},${n(q.y)}`).join(' ')

/**
 * The stops as PowerPoint blends them — two at 0 / 100 %: linear light,
 * smoothstep for a linear gradient; sRGB with weight t^1.87 for a path one.
 */
function sampled(stops: Stops, path = false) {
  const hex = stops.map((s) => ({ offset: s.offset, color: s.color as string, alpha: s.alpha }))
  return path ? pathGradientStops(hex) : officeGradientStops(hex)
}

export function stopsXml(stops: Stops, path = false): string {
  return sampled(stops, path)
    .map((s) => `<stop offset="${s.offset}" stop-color="${s.color}"${s.alpha != null && s.alpha < 1 ? ` stop-opacity="${s.alpha}"` : ''}/>`)
    .join('')
}

const rgbOf = (h: string) => {
  let s = h.replace('#', '')
  if (s.length === 3) s = s[0] + s[0] + s[1] + s[1] + s[2] + s[2]
  return [0, 2, 4].map((i) => parseInt(s.slice(i, i + 2), 16))
}
const hexOf = (c: number[]) => '#' + c.map((v) => Math.round(Math.min(255, Math.max(0, v))).toString(16).padStart(2, '0')).join('')

/** The colour at `t` (0..1) of a stop list, sRGB between the (sampled) stops. */
export function colorAt(stops: Stops, t: number, path = false): { color: string; alpha: number } {
  const s = [...sampled(stops, path)].sort((a, b) => a.offset - b.offset)
  if (!s.length) return { color: '#000000', alpha: 1 }
  if (t <= s[0].offset) return { color: s[0].color, alpha: s[0].alpha ?? 1 }
  for (let i = 1; i < s.length; i++) {
    if (t <= s[i].offset) {
      const a = s[i - 1]
      const b = s[i]
      const u = b.offset > a.offset ? (t - a.offset) / (b.offset - a.offset) : 1
      const ca = rgbOf(a.color)
      const cb = rgbOf(b.color)
      return { color: hexOf(ca.map((v, k) => v + (cb[k] - v) * u)), alpha: (a.alpha ?? 1) + ((b.alpha ?? 1) - (a.alpha ?? 1)) * u }
    }
  }
  const z = s[s.length - 1]
  return { color: z.color, alpha: z.alpha ?? 1 }
}

export interface FillOut {
  /** `fill="…"` for the shape's path. */
  attr: string
  /** Elements under the outline, clipped to it (the path then has `fill="none"`). */
  layer?: string
}

export interface FillCtx {
  /** The box the fill spans (the shape's, or its group's for `a:grpFill`). */
  box: Box
  /** The shape's outline (`d`), for `path="shape"` copies. */
  d: string
  id: string
  defs: string[]
  /** The shape's rotation, degrees — undone for `rotWithShape: false`. */
  rotation?: number
}

const unrotate = (c: FillCtx, rws: boolean | undefined) =>
  rws === false && c.rotation ? `rotate(${n(-c.rotation)} ${n(c.box.x + c.box.w / 2)} ${n(c.box.y + c.box.h / 2)})` : ''

/** A linear gradient with `scaled` / `tileRect` / `rotWithShape` (user space over the fill box). */
export function linearFill(f: LinearGradientFill, c: FillCtx): FillOut {
  const L = linearGradientLine(c.box, f.angle, f.scaled !== false, f.tile)
  const tr = [unrotate(c, f.rotWithShape), L.transform ? `matrix(${L.transform.map(n).join(' ')})` : ''].filter(Boolean).join(' ')
  c.defs.push(
    `<linearGradient id="${c.id}" gradientUnits="userSpaceOnUse" x1="${n(L.x1)}" y1="${n(L.y1)}" x2="${n(L.x2)}" y2="${n(L.y2)}"` +
      // tileRect: PowerPoint mirrors the gradient past the tile (flip or not)
      `${f.tile ? ' spreadMethod="reflect"' : ''}${tr ? ` gradientTransform="${tr}"` : ''}>${stopsXml(f.stops)}</linearGradient>`,
  )
  return { attr: `fill="url(#${c.id})"` }
}

/** `a:path` gradients: circle → a radial gradient; rect → four linear trapezoids + a flat focus; shape → outline copies. */
export function pathFill(f: PathGradientFill, c: FillCtx): FillOut {
  const tr = unrotate(c, f.rotWithShape)
  if (f.path === 'circle') {
    const g = circleGradient(c.box, f.focus)
    c.defs.push(
      `<radialGradient id="${c.id}" gradientUnits="userSpaceOnUse" cx="${n(g.cx)}" cy="${n(g.cy)}" r="${n(g.r)}" fx="${n(g.fx)}" fy="${n(g.fy)}"` +
        `${tr ? ` gradientTransform="${tr}"` : ''}>${stopsXml(f.stops, true)}</radialGradient>`,
    )
    return { attr: `fill="url(#${c.id})"` }
  }
  if (f.path === 'rect') {
    const g = rectGradient(c.box, f.focus)
    const first = colorAt(f.stops, 0, true)
    const op = (a: number) => (a < 1 ? ` fill-opacity="${n(a)}"` : '')
    let layer = `<rect x="${n(g.focus.x)}" y="${n(g.focus.y)}" width="${n(g.focus.w)}" height="${n(g.focus.h)}" fill="${first.color}"${op(first.alpha)}/>`
    g.regions.forEach((r, i) => {
      if (Math.hypot(r.to.x - r.from.x, r.to.y - r.from.y) < 1e-6) return
      // the outer corners pushed out along the seams, so outlines past the box are covered
      const [p0, p1, q1, q0] = r.poly
      const far = (p: Pt, q: Pt) => ({ x: q.x + (p.x - q.x) * 4, y: q.y + (p.y - q.y) * 4 })
      const id = `${c.id}-${i}`
      c.defs.push(
        `<linearGradient id="${id}" gradientUnits="userSpaceOnUse" x1="${n(r.from.x)}" y1="${n(r.from.y)}" x2="${n(r.to.x)}" y2="${n(r.to.y)}">${stopsXml(f.stops, true)}</linearGradient>`,
      )
      layer += `<polygon points="${pts([far(p0, q0), far(p1, q1), q1, q0])}" fill="url(#${id})"/>`
    })
    return { attr: 'fill="none"', layer: tr ? `<g transform="${tr}">${layer}</g>` : layer }
  }
  // shape: concentric copies of the outline about the focal point, outermost first
  const g = circleGradient(c.box, f.focus)
  const steps = shapeGradientSteps(64)
  const layer = steps
    .map((s) => {
      const k = colorAt(f.stops, s.t, true)
      return (
        `<path d="${c.d}" transform="translate(${n(g.fx)} ${n(g.fy)}) scale(${n(s.scale)}) translate(${n(-g.fx)} ${n(-g.fy)})" ` +
        `fill="${k.color}"${k.alpha < 1 ? ` fill-opacity="${n(k.alpha)}"` : ''}/>`
      )
    })
    .join('')
  return { attr: 'fill="none"', layer }
}

// ── picture fills ───────────────────────────────────────────

const NONE: FillToRect = { l: 0, t: 0, r: 0, b: 0 }

/** The picture placed so its `crop`ped part covers `r` (the rest falls outside and is clipped by the caller). */
function placed(src: string, r: Box, crop: FillToRect = NONE): string {
  const fw = r.w / Math.max(1e-6, 1 - crop.l - crop.r)
  const fh = r.h / Math.max(1e-6, 1 - crop.t - crop.b)
  return `<image href="${esc(src)}" x="${n(r.x - crop.l * fw)}" y="${n(r.y - crop.t * fh)}" width="${n(fw)}" height="${n(fh)}" preserveAspectRatio="none"/>`
}

const cropped = (c?: FillToRect) => !!c && (c.l !== 0 || c.t !== 0 || c.r !== 0 || c.b !== 0)

export function pictureFill(f: PictureFill, c: FillCtx): FillOut {
  const filter = f.effects?.length ? blipFilter(f.effects, `${c.id}-fx`) : ''
  if (filter) c.defs.push(filter)
  const fx = filter ? ` filter="url(#${c.id}-fx)"` : ''
  const op = f.alpha != null && f.alpha < 1 ? ` opacity="${n(f.alpha)}"` : ''
  const box = c.box
  if (f.tile) {
    const t = tileLayout(box, f.size ?? { w: box.w, h: box.h }, f.tile)
    const flip = f.tile.flip ?? 'none'
    const fxp = flip === 'x' || flip === 'xy'
    const fyp = flip === 'y' || flip === 'xy'
    const tr = unrotate(c, f.rotWithShape)
    const clip = cropped(f.crop)
    if (clip) c.defs.push(`<clipPath id="${c.id}-cell"><rect width="${n(t.w)}" height="${n(t.h)}"/></clipPath>`)
    // one cell per tile of the 1 × 1 / 2 × 1 / 1 × 2 / 2 × 2 repeat; flipped cells are mirrored
    const cell = (i: number, j: number) => {
      const m = i || j ? ` transform="translate(${n(i ? 2 * t.w : 0)} ${n(j ? 2 * t.h : 0)}) scale(${i ? -1 : 1} ${j ? -1 : 1})"` : ''
      const img = placed(f.src, { x: 0, y: 0, w: t.w, h: t.h }, f.crop)
      return `<g${m}>${clip ? `<g clip-path="url(#${c.id}-cell)">${img}</g>` : img}</g>`
    }
    let body = cell(0, 0)
    if (fxp) body += cell(1, 0)
    if (fyp) body += cell(0, 1)
    if (fxp && fyp) body += cell(1, 1)
    c.defs.push(
      `<pattern id="${c.id}" patternUnits="userSpaceOnUse" x="${n(t.x)}" y="${n(t.y)}" width="${n(t.w * (fxp ? 2 : 1))}" height="${n(t.h * (fyp ? 2 : 1))}"` +
        `${tr ? ` patternTransform="${tr}"` : ''}>${body}</pattern>`,
    )
    const rect = `<rect x="${n(box.x - box.w)}" y="${n(box.y - box.h)}" width="${n(box.w * 3)}" height="${n(box.h * 3)}" fill="url(#${c.id})"/>`
    return { attr: 'fill="none"', layer: `<g${fx}${op}>${rect}</g>` }
  }
  // stretch: the picture (crop applied) fills the box inset by `stretch`
  const s = f.stretch ?? NONE
  const r = { x: box.x + box.w * s.l, y: box.y + box.h * s.t, w: box.w * (1 - s.l - s.r), h: box.h * (1 - s.t - s.b) }
  let img = placed(f.src, r, f.crop)
  if (cropped(f.crop)) {
    c.defs.push(`<clipPath id="${c.id}-crop"><rect x="${n(r.x)}" y="${n(r.y)}" width="${n(r.w)}" height="${n(r.h)}"/></clipPath>`)
    img = `<g clip-path="url(#${c.id}-crop)">${img}</g>`
  }
  return { attr: 'fill="none"', layer: `<g${fx}${op}>${img}</g>` }
}

// ── a:blip effects → filter primitives ──────────────────────

const STEEP = 10000
const [WR, WG, WB] = grayWeights
const LUMA = `${WR} ${WG} ${WB} 0 0`

/** 256 discrete steps, 1 only at the channel value `v` (0..255) — an exact colour match. */
const exact = (v: number) => Array.from({ length: 256 }, (_, i) => (i === v ? 1 : 0)).join(' ')

const rgbFuncs = (attrs: string) => ['R', 'G', 'B'].map((ch) => `<feFunc${ch} ${attrs}/>`).join('')

function prims(effects: BlipEffect[], id: string, input: string, k: { i: number }): { markup: string; out: string } {
  let cur = input
  let m = ''
  const next = () => `${id}${k.i++}`
  const step = (body: (inp: string, res: string) => string) => {
    const res = next()
    m += body(cur, res)
    cur = res
  }
  for (const e of effects) {
    switch (e.type) {
      case 'alphaBiLevel':
        step((i, r) => `<feComponentTransfer in="${i}" result="${r}"><feFuncA type="linear" slope="${STEEP}" intercept="${n(0.5 - STEEP * e.thresh)}"/></feComponentTransfer>`)
        break
      case 'alphaCeiling':
        step((i, r) => `<feComponentTransfer in="${i}" result="${r}"><feFuncA type="linear" slope="${STEEP}" intercept="0"/></feComponentTransfer>`)
        break
      case 'alphaFloor':
        step((i, r) => `<feComponentTransfer in="${i}" result="${r}"><feFuncA type="linear" slope="${STEEP}" intercept="${1 - STEEP}"/></feComponentTransfer>`)
        break
      case 'alphaInv':
        step((i, r) =>
          e.color
            ? `<feComponentTransfer in="${i}" result="${r}i"><feFuncA type="table" tableValues="1 0"/></feComponentTransfer>` +
              `<feFlood flood-color="${e.color}" result="${r}f"/><feComposite in="${r}f" in2="${r}i" operator="in" result="${r}"/>`
            : `<feComponentTransfer in="${i}" result="${r}"><feFuncA type="table" tableValues="1 0"/></feComponentTransfer>`,
        )
        break
      case 'alphaMod': {
        // the picture's alpha × the alpha of the same picture through `cont`
        const before = cur
        const inner = prims(e.effects, id, before, k)
        m += inner.markup
        const res = next()
        m += `<feComposite in="${before}" in2="${inner.out}" operator="in" result="${res}"/>`
        cur = res
        break
      }
      case 'alphaModFix':
        step((i, r) => `<feComponentTransfer in="${i}" result="${r}"><feFuncA type="linear" slope="${n(e.amt)}"/></feComponentTransfer>`)
        break
      case 'alphaRepl':
        step((i, r) => `<feComponentTransfer in="${i}" result="${r}"><feFuncA type="linear" slope="0" intercept="${n(e.a)}"/></feComponentTransfer>`)
        break
      case 'biLevel':
        step(
          (i, r) =>
            `<feColorMatrix in="${i}" result="${r}l" type="matrix" values="${LUMA} ${LUMA} ${LUMA} 0 0 0 1 0"/>` +
            `<feComponentTransfer in="${r}l" result="${r}">${rgbFuncs(`type="linear" slope="${STEEP}" intercept="${n(0.5 - STEEP * e.thresh)}"`)}</feComponentTransfer>`,
        )
        break
      case 'blur':
        step((i, r) => `<feGaussianBlur in="${i}" stdDeviation="${n(e.rad / 2)}" result="${r}"/>`)
        break
      case 'clrChange': {
        const [fr, fg, fb] = rgbOf(e.from as string)
        step(
          (i, r) =>
            // 1 where each channel equals `from` exactly; their sum thresholded at 3 is the match mask
            `<feComponentTransfer in="${i}" result="${r}m">` +
            `<feFuncR type="discrete" tableValues="${exact(fr)}"/><feFuncG type="discrete" tableValues="${exact(fg)}"/><feFuncB type="discrete" tableValues="${exact(fb)}"/></feComponentTransfer>` +
            `<feColorMatrix in="${r}m" result="${r}k" type="matrix" values="0 0 0 0 0 0 0 0 0 0 0 0 0 0 0 1 1 1 0 -2.5"/>` +
            `<feComponentTransfer in="${r}k" result="${r}s"><feFuncA type="linear" slope="${STEEP}" intercept="0"/></feComponentTransfer>` +
            `<feFlood flood-color="${e.to}" result="${r}f"/>` +
            `<feComposite in="${r}f" in2="${r}s" operator="in" result="${r}t"/>` +
            `<feComposite in="${i}" in2="${r}s" operator="out" result="${r}o"/>` +
            `<feMerge result="${r}"><feMergeNode in="${r}o"/><feMergeNode in="${r}t"/></feMerge>`,
        )
        break
      }
      case 'clrRepl':
        step((i, r) => `<feFlood flood-color="${e.color}" result="${r}f"/><feComposite in="${r}f" in2="${i}" operator="in" result="${r}"/>`)
        break
      case 'duotone': {
        const [a, b] = e.colors.map((c) => rgbOf(c as string).map((v) => v / 255))
        const row = (ch: number) => `${n((b[ch] - a[ch]) * WR)} ${n((b[ch] - a[ch]) * WG)} ${n((b[ch] - a[ch]) * WB)} 0 ${n(a[ch])}`
        step((i, r) => `<feColorMatrix in="${i}" result="${r}" type="matrix" values="${row(0)} ${row(1)} ${row(2)} 0 0 0 1 0"/>`)
        break
      }
      case 'fillOverlay': {
        const mode = e.blend === 'over' ? 'normal' : e.blend === 'mult' ? 'multiply' : e.blend
        // over the whole picture box: PowerPoint turns a translucent area opaque (white × cyan → cyan)
        step((i, r) => `<feFlood flood-color="${e.color}" result="${r}f"/><feBlend in="${r}f" in2="${i}" mode="${mode}" result="${r}"/>`)
        break
      }
      case 'grayscl':
        step((i, r) => `<feColorMatrix in="${i}" result="${r}" type="matrix" values="${LUMA} ${LUMA} ${LUMA} 0 0 0 1 0"/>`)
        break
      case 'hsl': {
        // per-pixel HSL math → the closest affine colour matrix (`fitColorMatrix`)
        const [hue, sat, lum] = [e.hue ?? 0, e.sat ?? 0, e.lum ?? 0]
        if (hue % 360 === 0 && sat === 1 && lum === 1) break
        const M = fitColorMatrix((c) => hslPixel(c, hue, sat, lum))
        step((i, r) => `<feColorMatrix in="${i}" result="${r}" type="matrix" values="${matrixValues(M)}"/>`)
        break
      }
      case 'lum': {
        const t = lumTransfer(e.bright ?? 0, e.contrast ?? 0)
        step((i, r) => `<feComponentTransfer in="${i}" result="${r}">${rgbFuncs(`type="linear" slope="${n(t.slope)}" intercept="${n(t.intercept)}"`)}</feComponentTransfer>`)
        break
      }
      case 'tint': {
        const amt = e.amt ?? 0
        if (!amt) break
        const M = fitColorMatrix((c) => tintPixel(c, e.hue ?? 0, amt))
        step((i, r) => `<feColorMatrix in="${i}" result="${r}" type="matrix" values="${matrixValues(M)}"/>`)
        break
      }
    }
  }
  return { markup: m, out: cur }
}

/** A fitted 3 × 4 affine matrix as `feColorMatrix` values (alpha kept). */
const matrixValues = (M: number[][]) => M.map((r) => `${n(r[0])} ${n(r[1])} ${n(r[2])} 0 ${n(r[3])}`).join(' ') + ' 0 0 0 1 0'

/** The `a:blip` effects in order as one `<filter>` (sRGB, over the picture's own region). */
export function blipFilter(effects: BlipEffect[], id: string): string {
  const { markup } = prims(effects, `${id}-`, 'SourceGraphic', { i: 0 })
  if (!markup) return ''
  return `<filter id="${id}" x="0" y="0" width="1" height="1" color-interpolation-filters="sRGB">${markup}</filter>`
}
