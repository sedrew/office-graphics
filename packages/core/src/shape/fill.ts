/**
 * shape/fill.ts — fill geometry + picture-effect math (`EG_FillProperties`). Pure.
 *
 * Measured on PowerPoint 16.93 (`shapes/tests/powerpoint/fills.sh`: PDF +
 * `Shape.Export` PNGs of its own renderer):
 *
 *  Path gradients (`a:path` + `a:fillToRect` l t r b, fractions inset from the box):
 *   - the last stop is reached exactly at the box (`PATH_OVERSHOOT` = 1);
 *     two stops at 0 / 100 % blend in sRGB with the weight t^1.87
 *     (`PATH_GAMMA`, `pathGradientStops` in `color/`), any other stop list
 *     linearly in sRGB — fitted to 0.003–0.005 rms on three focus settings;
 *   - `circle`: a radial gradient whose OUTER circle stays centred on the box
 *     (radius = half-diagonal) and whose focal point is
 *     (w · l / (l + r), h · t / (t + b));
 *   - `rect`: the fillToRect is a flat region at the first stop; outside it,
 *     t = the distance past its edge ÷ that edge's distance to the box edge,
 *     the larger of x and y — rectangles with diagonal seams;
 *   - `shape`: concentric copies of the outline about the same focal point.
 *  Linear options: `lin/@scaled` 1 lays the gradient out in the box's unit
 *  square (iso-lines follow the aspect), 0 keeps the true angle; `tileRect` maps the
 *  gradient onto a sub-rectangle and MIRRORS past it (flip or not).
 *  Picture fills: a 100 % tile is the picture's px × 72 / dpi (no DPI in the
 *  file: 144, PowerPoint for Mac); `tx` / `ty` shift it, `algn` anchors it,
 *  `flip` mirrors every other tile.
 *  Picture effects (CT_Blip children) — see `lumTransfer`, `hslSwapped`,
 *  `grayWeights`, `tintHue`; `blur` makes PowerPoint 16.93 draw nothing.
 */
import type { Box, Pt } from '../geometry/types.js'
import { rgbToHsl, hslToRgb } from '../color/color.js'

/** Where a path gradient reaches its last stop, × the distance to the box edge (measured: at the edge). */
export const PATH_OVERSHOOT = 1

/** Two stops at 0 / 100 % of a path gradient blend in sRGB with this power of t. */
export const PATH_GAMMA = 1.87

/** `a:fillToRect`, fractions inset from the box edges (DrawingML l t r b ÷ 100000). */
export interface FillToRect {
  l: number
  t: number
  r: number
  b: number
}

const CENTRE: FillToRect = { l: 0.5, t: 0.5, r: 0.5, b: 0.5 }

/** The focal point of a path gradient. */
export function pathFocus(box: Box, f: FillToRect = CENTRE): Pt {
  const fx = f.l + f.r > 0 ? f.l / (f.l + f.r) : 0.5
  const fy = f.t + f.b > 0 ? f.t / (f.t + f.b) : 0.5
  return { x: box.x + box.w * fx, y: box.y + box.h * fy }
}

/** `path="circle"`: a radial gradient — outer circle centred on the box, focal point from the fillToRect. */
export function circleGradient(box: Box, f?: FillToRect): { cx: number; cy: number; r: number; fx: number; fy: number } {
  const F = pathFocus(box, f)
  return { cx: box.x + box.w / 2, cy: box.y + box.h / 2, r: (Math.hypot(box.w, box.h) / 2) * PATH_OVERSHOOT, fx: F.x, fy: F.y }
}

/**
 * `path="rect"`: four trapezoids around the flat focus rectangle, each a
 * linear gradient from the focus edge (t = 0) out to where t = 1 (the box edge
 * pushed out by `PATH_OVERSHOOT`), split along the diagonals from the focus
 * corners to the box corners.
 */
export function rectGradient(box: Box, f: FillToRect = CENTRE): {
  focus: Box
  regions: { poly: Pt[]; from: Pt; to: Pt }[]
} {
  const x0 = box.x + box.w * f.l
  const x1 = box.x + box.w * (1 - f.r)
  const y0 = box.y + box.h * f.t
  const y1 = box.y + box.h * (1 - f.b)
  const fx0 = Math.min(x0, x1)
  const fx1 = Math.max(x0, x1)
  const fy0 = Math.min(y0, y1)
  const fy1 = Math.max(y0, y1)
  const X0 = box.x
  const X1 = box.x + box.w
  const Y0 = box.y
  const Y1 = box.y + box.h
  const k = PATH_OVERSHOOT
  const mid = (fy0 + fy1) / 2
  const midx = (fx0 + fx1) / 2
  return {
    focus: { x: fx0, y: fy0, w: fx1 - fx0, h: fy1 - fy0 },
    regions: [
      // top / bottom / left / right
      { poly: [{ x: X0, y: Y0 }, { x: X1, y: Y0 }, { x: fx1, y: fy0 }, { x: fx0, y: fy0 }], from: { x: midx, y: fy0 }, to: { x: midx, y: fy0 - (fy0 - Y0) * k } },
      { poly: [{ x: X0, y: Y1 }, { x: X1, y: Y1 }, { x: fx1, y: fy1 }, { x: fx0, y: fy1 }], from: { x: midx, y: fy1 }, to: { x: midx, y: fy1 + (Y1 - fy1) * k } },
      { poly: [{ x: X0, y: Y0 }, { x: X0, y: Y1 }, { x: fx0, y: fy1 }, { x: fx0, y: fy0 }], from: { x: fx0, y: mid }, to: { x: fx0 - (fx0 - X0) * k, y: mid } },
      { poly: [{ x: X1, y: Y0 }, { x: X1, y: Y1 }, { x: fx1, y: fy1 }, { x: fx1, y: fy0 }], from: { x: fx1, y: mid }, to: { x: fx1 + (X1 - fx1) * k, y: mid } },
    ],
  }
}

/** `path="shape"`: the scale factors (about the focal point) and gradient positions of `n` concentric outline copies, outermost first. */
export function shapeGradientSteps(n = 48): { scale: number; t: number }[] {
  const out: { scale: number; t: number }[] = []
  for (let i = 0; i < n; i++) {
    const t = 1 - i / n
    out.push({ scale: t * PATH_OVERSHOOT, t: Math.max(0, t - 0.5 / n) })
  }
  return out
}

/**
 * Linear gradient end points. `scaled` (the default, `lin/@scaled="1"`): the
 * gradient is laid out in the box's UNIT square — corner to corner at 45°,
 * iso-lines perpendicular there (so they follow the box's aspect) — and
 * `transform` (`[a b c d e f]`, an SVG matrix) stretches it onto the box;
 * otherwise the true angle in user space, the vector spanning the box's
 * projection. `tile` maps it onto a sub-rectangle (fractions inset l t r b).
 * Measured: scaled 45° on 320 × 100 → t = 0.501 u + 0.500 v; true 45° →
 * t = 0.764 u + 0.238 v (both ±0.001).
 */
export function linearGradientLine(
  box: Box,
  angle: number,
  scaled = true,
  tile?: FillToRect,
): { x1: number; y1: number; x2: number; y2: number; transform?: [number, number, number, number, number, number] } {
  const b = tile ? { x: box.x + box.w * tile.l, y: box.y + box.h * tile.t, w: box.w * (1 - tile.l - tile.r), h: box.h * (1 - tile.t - tile.b) } : box
  const a = (angle * Math.PI) / 180
  const ux = Math.cos(a)
  const uy = Math.sin(a)
  if (scaled) {
    const half = (Math.abs(ux) + Math.abs(uy)) / 2
    return { x1: 0.5 - ux * half, y1: 0.5 - uy * half, x2: 0.5 + ux * half, y2: 0.5 + uy * half, transform: [b.w, 0, 0, b.h, b.x, b.y] }
  }
  const cx = b.x + b.w / 2
  const cy = b.y + b.h / 2
  const half = (Math.abs(ux) * b.w + Math.abs(uy) * b.h) / 2
  return { x1: cx - ux * half, y1: cy - uy * half, x2: cx + ux * half, y2: cy + uy * half }
}

// ── picture fills ───────────────────────────────────────────

export type TileAlign = 'tl' | 't' | 'tr' | 'l' | 'ctr' | 'r' | 'bl' | 'b' | 'br'

/** `a:tile`: where the tile grid starts and how big a tile is, pt. */
export function tileLayout(
  box: Box,
  natural: { w: number; h: number },
  tile: { tx?: number; ty?: number; sx?: number; sy?: number; algn?: TileAlign },
): { x: number; y: number; w: number; h: number } {
  const w = natural.w * (tile.sx ?? 1)
  const h = natural.h * (tile.sy ?? 1)
  const al = tile.algn ?? 'tl'
  const ax = al === 'tl' || al === 'l' || al === 'bl' ? 0 : al === 'tr' || al === 'r' || al === 'br' ? 1 : 0.5
  const ay = al === 'tl' || al === 't' || al === 'tr' ? 0 : al === 'bl' || al === 'b' || al === 'br' ? 1 : 0.5
  // the anchor point of the box gets the matching point of a tile
  const x = box.x + box.w * ax - w * ax + (tile.tx ?? 0)
  const y = box.y + box.h * ay - h * ay + (tile.ty ?? 0)
  return { x, y, w, h }
}

/** A picture's natural size, pt: px × 72 / dpi (no DPI: 144, as PowerPoint for Mac reads it). */
export const naturalSize = (px: { w: number; h: number }, dpi = 144) => ({ w: (px.w * 72) / dpi, h: (px.h * 72) / dpi })

/** `a:grayscl` / `a:biLevel` / `a:duotone`: luminance weights over sRGB (BT.709; 220 40 40 → 78). */
export const grayWeights: [number, number, number] = [0.2126, 0.7152, 0.0722]

/**
 * `a:lum` → a per-channel linear map c' = slope · c + intercept (0..1):
 * c' = s · (c + B/2 − 0.5) + 0.5 + B/2, s = 1 / (1 − contrast) for a positive
 * contrast, 1 + contrast for a negative one (five settings, ±1 / 255).
 */
export function lumTransfer(bright = 0, contrast = 0): { slope: number; intercept: number } {
  const s = contrast >= 0 ? 1 / Math.max(1e-6, 1 - contrast) : 1 + contrast
  return { slope: s, intercept: s * (bright / 2 - 0.5) + 0.5 + bright / 2 }
}

/**
 * `a:hsl` as PowerPoint applies it: the hue turns by `hue`°, and the two
 * other attributes are SWAPPED — `sat` scales the lightness, `lum` the
 * saturation (100 % = unchanged; measured: sat 50 % lum 0 → grey at half the
 * lightness, sat 0 → black).
 */
export const hslSwapped = (hue: number, sat: number, lum: number) => ({ hue, lightness: sat, saturation: lum })

/** `a:tint`: each pixel's hue moves toward `hue` by `amt` along the shorter arc (S and L kept). */
export function tintHue(h: number, hue: number, amt: number): number {
  let d = (((hue - h) % 360) + 540) % 360 - 180
  return (((h + d * amt) % 360) + 360) % 360
}

type RGB3 = [number, number, number]

/** `a:tint` on one 0..1 sRGB pixel: the hue moves toward `hue` by `amt`, S and L kept. */
export function tintPixel(c: RGB3, hue: number, amt: number): RGB3 {
  const [h, s, l] = rgbToHsl(c)
  return hslToRgb(tintHue(h, hue, amt), s, l)
}

/** `a:hsl` on one 0..1 sRGB pixel, as PowerPoint draws it (`hslSwapped`): hue added, lightness × sat, saturation × lum. */
export function hslPixel(c: RGB3, hue: number, sat: number, lum: number): RGB3 {
  const [h, s, l] = rgbToHsl(c)
  const k = hslSwapped(hue, sat, lum)
  const cl = (v: number) => Math.max(0, Math.min(1, v))
  return hslToRgb((((h + k.hue) % 360) + 360) % 360, cl(s * k.saturation), cl(l * k.lightness))
}

/**
 * The affine colour matrix (3 rows of `r g b 1` weights) closest, in least
 * squares over an n³ sRGB grid, to a per-pixel colour function — how a
 * non-linear picture effect (`tint`, `hsl`) becomes one SVG `feColorMatrix`.
 */
export function fitColorMatrix(fn: (c: RGB3) => RGB3, n = 6): number[][] {
  const A = Array.from({ length: 4 }, () => [0, 0, 0, 0])
  const B = Array.from({ length: 4 }, () => [0, 0, 0])
  for (let i = 0; i < n; i++)
    for (let j = 0; j < n; j++)
      for (let k = 0; k < n; k++) {
        const x: RGB3 = [i / (n - 1), j / (n - 1), k / (n - 1)]
        const y = fn(x)
        const row = [x[0], x[1], x[2], 1]
        for (let p = 0; p < 4; p++) {
          for (let q = 0; q < 4; q++) A[p][q] += row[p] * row[q]
          for (let q = 0; q < 3; q++) B[p][q] += row[p] * y[q]
        }
      }
  // Gauss–Jordan on the 4 × 4 normal equations (symmetric positive definite)
  for (let c = 0; c < 4; c++) {
    let piv = c
    for (let r = c + 1; r < 4; r++) if (Math.abs(A[r][c]) > Math.abs(A[piv][c])) piv = r
    ;[A[c], A[piv]] = [A[piv], A[c]]
    ;[B[c], B[piv]] = [B[piv], B[c]]
    for (let r = 0; r < 4; r++) {
      if (r === c) continue
      const f = A[r][c] / A[c][c]
      for (let q = 0; q < 4; q++) A[r][q] -= f * A[c][q]
      for (let q = 0; q < 3; q++) B[r][q] -= f * B[c][q]
    }
  }
  const beta = B.map((r, i) => r.map((v) => v / A[i][i]))
  return [0, 1, 2].map((ch) => [beta[0][ch], beta[1][ch], beta[2][ch], beta[3][ch]])
}
