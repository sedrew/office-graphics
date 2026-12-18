/**
 * color/color.ts — DrawingML colour (`EG_ColorChoice` + `EG_ColorTransform`),
 * resolved to sRGB. Pure, no dependencies.
 *
 * A `ColorSpec` is one of the six colour elements — `srgbClr`, `schemeClr`,
 * `prstClr`, `sysClr`, `hslClr`, `scrgbClr` — with its ordered list of
 * transforms (all 28 of the schema). A plain string is shorthand: `#RRGGBB`
 * / `RRGGBB`, a scheme name (`accent1`, `tx1`, `bg2`, `phClr` …) or a preset
 * name (`red`, `dkBlue` …).
 *
 * Units are friendly, not OOXML-raw: percentages as fractions (`lumMod` 0.75
 * = `val="75000"`), angles in degrees; `toOoxmlMods` converts back.
 *
 * Colour spaces, as Office / LibreOffice apply them:
 *   tint, shade, red*, green*, blue*  linear RGB (`scRGB`) — tint mixes toward
 *                                     white, shade toward black
 *   inv                               linear RGB too (1 − c)
 *   hue*, sat*, lum*, comp            HSL over sRGB (lumMod 0.6 + lumOff 0.4 of
 *                                     4472C4 = 8FAADC, Office's "Lighter 40 %")
 *   gray                              BT.709 luma over sRGB
 *   gamma / invGamma                  the sRGB encode / decode curve on the values
 *   alpha*                            the alpha channel
 *
 * Checked on PowerPoint 16.93: 61 colours (every element and transform) export
 * within ±1 of these rules (`core/tests/color.test.ts`).
 */
import { PRESET_COLORS, SYSTEM_COLORS, type PresetColorName, type SystemColorName } from './tables.js'

export type { PresetColorName, SystemColorName }

/** `ST_SchemeColorVal`. */
export type SchemeColorName =
  | 'bg1' | 'tx1' | 'bg2' | 'tx2'
  | 'accent1' | 'accent2' | 'accent3' | 'accent4' | 'accent5' | 'accent6'
  | 'hlink' | 'folHlink' | 'phClr'
  | 'dk1' | 'lt1' | 'dk2' | 'lt2'

/** The 12 colours a theme (`a:clrScheme`) defines. */
export type ThemeColorName = 'dk1' | 'lt1' | 'dk2' | 'lt2' | 'accent1' | 'accent2' | 'accent3' | 'accent4' | 'accent5' | 'accent6' | 'hlink' | 'folHlink'

/** `EG_ColorTransform` — the 28 transforms. */
export type ColorModName =
  | 'tint' | 'shade' | 'comp' | 'inv' | 'gray'
  | 'alpha' | 'alphaOff' | 'alphaMod'
  | 'hue' | 'hueOff' | 'hueMod'
  | 'sat' | 'satOff' | 'satMod'
  | 'lum' | 'lumOff' | 'lumMod'
  | 'red' | 'redOff' | 'redMod'
  | 'green' | 'greenOff' | 'greenMod'
  | 'blue' | 'blueOff' | 'blueMod'
  | 'gamma' | 'invGamma'

/** A transform and its value: fractions for percentages (0.75 = 75 %), degrees for `hue` / `hueOff`. `comp` `inv` `gray` `gamma` `invGamma` take none. */
export type ColorMod = readonly [ColorModName, number?]

export type ColorSpec =
  | string
  | { srgb: string; mods?: readonly ColorMod[] }
  | { scheme: SchemeColorName; mods?: readonly ColorMod[] }
  | { prst: PresetColorName; mods?: readonly ColorMod[] }
  /** `lastClr`: the colour the system had when saved — rendered when present. */
  | { sys: SystemColorName; lastClr?: string; mods?: readonly ColorMod[] }
  /** h: degrees, s / l: 0..1 */
  | { hsl: { h: number; s: number; l: number }; mods?: readonly ColorMod[] }
  /** linear r / g / b, 0..1 */
  | { scrgb: { r: number; g: number; b: number }; mods?: readonly ColorMod[] }

/**
 * A theme's colours + the colour map (`p:clrMap` / `c:clrMapOvr`) that says
 * what `bg1` `tx1` `bg2` `tx2` stand for. `phClr` is the placeholder a style
 * reference fills in (`p:style/a:fillRef` …).
 */
export interface ColorContext {
  scheme?: Partial<Record<ThemeColorName, string>>
  clrMap?: Partial<Record<'bg1' | 'tx1' | 'bg2' | 'tx2' | 'accent1' | 'accent2' | 'accent3' | 'accent4' | 'accent5' | 'accent6' | 'hlink' | 'folHlink', ThemeColorName>>
  phClr?: ColorSpec
}

/** The Office 2013+ theme ("Office"). */
export const OFFICE_SCHEME: Record<ThemeColorName, string> = {
  dk1: '#000000',
  lt1: '#FFFFFF',
  dk2: '#44546A',
  lt2: '#E7E6E6',
  accent1: '#4472C4',
  accent2: '#ED7D31',
  accent3: '#A5A5A5',
  accent4: '#FFC000',
  accent5: '#5B9BD5',
  accent6: '#70AD47',
  hlink: '#0563C1',
  folHlink: '#954F72',
}

/** The default colour map: light background, dark text. */
export const DEFAULT_CLR_MAP = { bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2' } as const

export interface ResolvedColor {
  /** `#RRGGBB` */
  hex: string
  /** 0..1 */
  alpha: number
}

const SCHEME_NAMES = new Set<string>(['bg1', 'tx1', 'bg2', 'tx2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink', 'phClr', 'dk1', 'lt1', 'dk2', 'lt2'])

/** Is this string a scheme colour name (`accent1`, `tx1`, `phClr` …)? */
export const isSchemeName = (s: string): s is SchemeColorName => SCHEME_NAMES.has(s)

/** The element a `ColorSpec` stands for, with its mods — a plain string normalized. */
export function normalizeColor(c: ColorSpec): Exclude<ColorSpec, string> {
  if (typeof c !== 'string') return c
  const s = c.trim()
  if (/^#?[0-9a-f]{6}$/i.test(s)) return { srgb: s.replace('#', '').toUpperCase() }
  if (/^#?[0-9a-f]{3}$/i.test(s)) return { srgb: s.replace('#', '').replace(/./g, (d) => d + d).toUpperCase() }
  if (isSchemeName(s)) return { scheme: s }
  if (s in PRESET_COLORS) return { prst: s as PresetColorName }
  return { srgb: '000000' }
}

// ── colour spaces ──────────────────────────────────────────

type RGB = [number, number, number] // sRGB 0..1

const toLin = (c: number) => (c <= 0.04045 ? c / 12.92 : Math.pow((c + 0.055) / 1.055, 2.4))
const toSrgb = (c: number) => (c <= 0.0031308 ? c * 12.92 : 1.055 * Math.pow(c, 1 / 2.4) - 0.055)
const clamp01 = (v: number) => Math.max(0, Math.min(1, v))

function hexRgb(h: string): RGB {
  const n = parseInt(h.replace('#', '').slice(0, 6), 16)
  return [((n >> 16) & 255) / 255, ((n >> 8) & 255) / 255, (n & 255) / 255]
}

function rgbHex(c: RGB): string {
  return '#' + c.map((v) => Math.round(clamp01(v) * 255).toString(16).padStart(2, '0')).join('').toUpperCase()
}

/** sRGB → HSL (h degrees, s / l 0..1). */
export function rgbToHsl([r, g, b]: RGB): [number, number, number] {
  const max = Math.max(r, g, b)
  const min = Math.min(r, g, b)
  const l = (max + min) / 2
  if (max === min) return [0, 0, l]
  const d = max - min
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min)
  const h = max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4
  return [h * 60, s, l]
}

/** HSL (h degrees, s / l 0..1) → sRGB. */
export function hslToRgb(h: number, s: number, l: number): RGB {
  h = ((h % 360) + 360) % 360
  if (s === 0) return [l, l, l]
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s
  const p = 2 * l - q
  const f = (t: number) => {
    t = ((t % 1) + 1) % 1
    if (t < 1 / 6) return p + (q - p) * 6 * t
    if (t < 1 / 2) return q
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6
    return p
  }
  return [f(h / 360 + 1 / 3), f(h / 360), f(h / 360 - 1 / 3)]
}

/** Apply transforms in order to an sRGB colour + alpha. */
export function applyColorMods(rgb: RGB, alpha: number, mods: readonly ColorMod[] = []): { rgb: RGB; alpha: number } {
  let c: RGB = [...rgb]
  let a = alpha
  const hsl = (fn: (h: number, s: number, l: number) => [number, number, number]) => {
    const [h, s, l] = rgbToHsl(c)
    const [h2, s2, l2] = fn(h, s, l)
    c = hslToRgb(h2, clamp01(s2), clamp01(l2))
  }
  const lin = (fn: (v: [number, number, number]) => [number, number, number]) => {
    const v = fn([toLin(c[0]), toLin(c[1]), toLin(c[2])])
    c = [toSrgb(clamp01(v[0])), toSrgb(clamp01(v[1])), toSrgb(clamp01(v[2]))]
  }
  const ch = (k: 0 | 1 | 2, f: (x: number) => number) => lin((v) => {
    const o: [number, number, number] = [...v]
    o[k] = f(o[k])
    return o
  })
  for (const [name, v0] of mods) {
    const v = v0 ?? 0
    switch (name) {
      case 'tint':
        lin((x) => x.map((y) => 1 - (1 - y) * v) as [number, number, number])
        break
      case 'shade':
        lin((x) => x.map((y) => y * v) as [number, number, number])
        break
      case 'comp':
        hsl((h, s, l) => [h + 180, s, l])
        break
      case 'inv':
        // in linear RGB (PowerPoint 16.93: 3C8DBC → FADEBB)
        lin((x) => x.map((y) => 1 - y) as [number, number, number])
        break
      case 'gray': {
        // BT.709 weights over sRGB (3C8DBC → 7F7F7F)
        const g = 0.2126 * c[0] + 0.7152 * c[1] + 0.0722 * c[2]
        c = [g, g, g]
        break
      }
      case 'alpha':
        a = v
        break
      case 'alphaOff':
        a += v
        break
      case 'alphaMod':
        a *= v
        break
      case 'hue':
        hsl((_, s, l) => [v, s, l])
        break
      case 'hueOff':
        hsl((h, s, l) => [h + v, s, l])
        break
      case 'hueMod':
        hsl((h, s, l) => [h * v, s, l])
        break
      case 'sat':
        hsl((h, _, l) => [h, v, l])
        break
      case 'satOff':
        hsl((h, s, l) => [h, s + v, l])
        break
      case 'satMod':
        hsl((h, s, l) => [h, s * v, l])
        break
      case 'lum':
        hsl((h, s) => [h, s, v])
        break
      case 'lumOff':
        hsl((h, s, l) => [h, s, l + v])
        break
      case 'lumMod':
        hsl((h, s, l) => [h, s, l * v])
        break
      case 'red':
        ch(0, () => v)
        break
      case 'redOff':
        ch(0, (x) => x + v)
        break
      case 'redMod':
        ch(0, (x) => x * v)
        break
      case 'green':
        ch(1, () => v)
        break
      case 'greenOff':
        ch(1, (x) => x + v)
        break
      case 'greenMod':
        ch(1, (x) => x * v)
        break
      case 'blue':
        ch(2, () => v)
        break
      case 'blueOff':
        ch(2, (x) => x + v)
        break
      case 'blueMod':
        ch(2, (x) => x * v)
        break
      case 'gamma':
        // the sRGB encoding curve applied to the values (3C8DBC → 85C4DF)
        c = c.map((y) => toSrgb(clamp01(y))) as RGB
        break
      case 'invGamma':
        // the sRGB decoding curve (3C8DBC → 0C4480)
        c = c.map((y) => toLin(clamp01(y))) as RGB
        break
    }
  }
  return { rgb: c.map(clamp01) as RGB, alpha: clamp01(a) }
}

/** Resolve a colour to sRGB hex + alpha against a theme / colour map / placeholder. */
export function resolveColorSpec(spec: ColorSpec, ctx: ColorContext = {}, depth = 0): ResolvedColor {
  const c = normalizeColor(spec)
  let base: ResolvedColor
  if ('srgb' in c) base = { hex: '#' + c.srgb.replace('#', '').toUpperCase(), alpha: 1 }
  else if ('prst' in c) base = { hex: '#' + (PRESET_COLORS[c.prst] ?? '000000'), alpha: 1 }
  else if ('sys' in c) base = { hex: '#' + (c.lastClr?.replace('#', '') ?? SYSTEM_COLORS[c.sys] ?? '000000').toUpperCase(), alpha: 1 }
  else if ('hsl' in c) base = { hex: rgbHex(hslToRgb(c.hsl.h, clamp01(c.hsl.s), clamp01(c.hsl.l))), alpha: 1 }
  else if ('scrgb' in c) base = { hex: rgbHex([toSrgb(clamp01(c.scrgb.r)), toSrgb(clamp01(c.scrgb.g)), toSrgb(clamp01(c.scrgb.b))]), alpha: 1 }
  else {
    // scheme: phClr → the placeholder; bg / tx through the colour map; then the theme
    if (c.scheme === 'phClr') {
      base = ctx.phClr != null && depth < 4 ? resolveColorSpec(ctx.phClr, { ...ctx, phClr: undefined }, depth + 1) : { hex: '#000000', alpha: 1 }
    } else {
      const map = { ...DEFAULT_CLR_MAP, ...ctx.clrMap } as Record<string, ThemeColorName>
      const name = (map[c.scheme] ?? c.scheme) as ThemeColorName
      const hex = ctx.scheme?.[name] ?? OFFICE_SCHEME[name] ?? '#000000'
      base = { hex: hex.startsWith('#') ? hex.toUpperCase() : '#' + hex.toUpperCase(), alpha: 1 }
    }
  }
  if (!c.mods?.length) return base
  const r = applyColorMods(hexRgb(base.hex), base.alpha, c.mods)
  return { hex: rgbHex(r.rgb), alpha: r.alpha }
}

/** Mods → OOXML attribute values (`lumMod` 0.75 → 75000, `hueOff` 30° → 1800000). */
export function toOoxmlMods(mods: readonly ColorMod[] = []): { name: ColorModName; val?: number }[] {
  const ANGLE = new Set<ColorModName>(['hue', 'hueOff'])
  const NONE = new Set<ColorModName>(['comp', 'inv', 'gray', 'gamma', 'invGamma'])
  return mods.map(([name, v]) =>
    NONE.has(name) ? { name } : { name, val: Math.round((v ?? 0) * (ANGLE.has(name) ? 60000 : 100000)) },
  )
}

/** The DrawingML element of a colour: its tag, its value attribute(s) and its transforms (OOXML units). */
export function toOoxmlColor(spec: ColorSpec): { el: 'srgbClr' | 'schemeClr' | 'prstClr' | 'sysClr' | 'hslClr' | 'scrgbClr'; attrs: Record<string, string | number>; mods: { name: ColorModName; val?: number }[] } {
  const c = normalizeColor(spec)
  const mods = toOoxmlMods(c.mods)
  if ('srgb' in c) return { el: 'srgbClr', attrs: { val: c.srgb.replace('#', '').toUpperCase() }, mods }
  if ('scheme' in c) return { el: 'schemeClr', attrs: { val: c.scheme }, mods }
  if ('prst' in c) return { el: 'prstClr', attrs: { val: c.prst }, mods }
  if ('sys' in c) return { el: 'sysClr', attrs: { val: c.sys, ...(c.lastClr ? { lastClr: c.lastClr.replace('#', '').toUpperCase() } : {}) }, mods }
  if ('hsl' in c)
    return { el: 'hslClr', attrs: { hue: Math.round(c.hsl.h * 60000), sat: Math.round(c.hsl.s * 100000), lum: Math.round(c.hsl.l * 100000) }, mods }
  return { el: 'scrgbClr', attrs: { r: Math.round(c.scrgb.r * 100000), g: Math.round(c.scrgb.g * 100000), b: Math.round(c.scrgb.b * 100000) }, mods }
}

export interface GradientStopHex {
  /** 0..1 */
  offset: number
  /** `#RRGGBB` */
  color: string
  alpha?: number
}

/**
 * PowerPoint blends a two-stop gradient whose stops sit at 0 % and 100 % in
 * LINEAR RGB along a smoothstep (3t² − 2t³): black → white is 86 / 185 / 243
 * at 20 / 50 / 80 %, not 51 / 128 / 204 — within 5 / 255 of the whole row
 * (sRGB blending is up to 58 off). With more stops, or stops off the ends, it
 * blends in sRGB like SVG. Measured on PowerPoint 16.93's own renderer
 * (`Shape.Export` → PNG) and its PDF export. SVG / resvg only blend in sRGB,
 * so such a gradient is handed over as `n` sRGB stops sampled along that
 * blend; any other stop list is returned as is.
 */
export function officeGradientStops(stops: readonly GradientStopHex[], n = 24): GradientStopHex[] {
  if (stops.length !== 2) return [...stops]
  const [a, b] = [...stops].sort((x, y) => x.offset - y.offset)
  if (a.offset > 1e-6 || b.offset < 1 - 1e-6) return [...stops]
  const ca = hexRgb(a.color).map(toLin)
  const cb = hexRgb(b.color).map(toLin)
  if (ca.every((v, i) => Math.abs(v - cb[i]) < 1e-9)) return [...stops]
  const aa = a.alpha ?? 1
  const ab = b.alpha ?? 1
  const out: GradientStopHex[] = []
  for (let k = 0; k <= n; k++) {
    const t = k / n
    const e = t * t * (3 - 2 * t)
    const c = ca.map((v, i) => toSrgb(v + (cb[i] - v) * e)) as RGB
    const al = aa + (ab - aa) * e
    out.push({ offset: +t.toFixed(4), color: rgbHex(c), ...(a.alpha != null || b.alpha != null ? { alpha: +al.toFixed(4) } : {}) })
  }
  return out
}

/**
 * A path gradient's stops as PowerPoint blends them: two stops at 0 / 100 %
 * mix in sRGB with the weight t^`gamma` (1.87, measured on its path / rect /
 * circle fills), sampled into `n + 1` stops; any other stop list as it is.
 */
export function pathGradientStops(stops: readonly GradientStopHex[], gamma = 1.87, n = 24): GradientStopHex[] {
  if (stops.length !== 2) return [...stops]
  const [a, b] = [...stops].sort((x, y) => x.offset - y.offset)
  if (a.offset > 1e-6 || b.offset < 1 - 1e-6) return [...stops]
  const ca = hexRgb(a.color)
  const cb = hexRgb(b.color)
  const aa = a.alpha ?? 1
  const ab = b.alpha ?? 1
  const out: GradientStopHex[] = []
  for (let k = 0; k <= n; k++) {
    const t = k / n
    const e = t ** gamma
    const c = ca.map((v, i) => v + (cb[i] - v) * e) as RGB
    out.push({ offset: +t.toFixed(4), color: rgbHex(c), ...(a.alpha != null || b.alpha != null ? { alpha: +(aa + (ab - aa) * e).toFixed(4) } : {}) })
  }
  return out
}
