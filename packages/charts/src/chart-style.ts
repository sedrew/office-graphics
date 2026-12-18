/**
 * chart-style.ts — the 48 built-in chart styles (`c:style`), as PowerPoint
 * 16.93 draws a chart that has no colours of its own.
 *
 * The styles form an 8 × 6 grid. The column ((style − 1) % 8) picks the
 * colours: 0 greys, 1 the accents in turn, 2…7 shades of one accent. The row
 * (⌊(style − 1) / 8⌋) picks the look: 0 flat, 1 flat with white outlines,
 * 2 a vertical gradient, 3 gradient + darker outline, 4 flat + darker outline
 * on a tinted plot area inside a grey chart border, 5 gradient on black.
 * Colours are DrawingML shade / tint, i.e. in LINEAR RGB (one factor fits all
 * three channels of every accent): the accents column is shade 76 %, an
 * accent's shades are shade 50 / 70 / 90 % then tint 10 / 31.5 / 50 %. The
 * gradients of rows 2, 3 and 5 approximate PowerPoint's lighting.
 */
import type { ChartTheme } from './theme.js'

const GREYS = ['#555555', '#9E9E9E', '#727272', '#464646', '#848484', '#C1C1C1']
/** Monochrome series 1…6: shade (× m, linear RGB), then tint (toward white by t). */
const MONO: ({ m: number } | { t: number })[] = [{ m: 0.5 }, { m: 0.7 }, { m: 0.9 }, { t: 0.1 }, { t: 0.315 }, { t: 0.5 }]

export interface StyleLook {
  palette: string[]
  /** Default series outline (bars / areas), or none. */
  seriesLine: 'white' | 'darker' | null
  /** Default series fill as a vertical light → dark gradient. */
  seriesGradient: boolean
  chartFill: string | null
  chartBorder: string | null
  plotFill: string | null
  fontColor: string | null
}

export function styleLook(style: number, accents: string[]): StyleLook {
  const s = Math.max(1, Math.min(48, Math.round(style)))
  const col = (s - 1) % 8
  const row = Math.floor((s - 1) / 8)
  const gradient = row === 2 || row === 3 || row === 5
  const palette =
    col === 0
      ? GREYS
      : col === 1
        ? // the gradient rows start from the accents themselves; the flat ones shade them 76 %
          accents.slice(0, 6).map((a) => (gradient ? a : lum(a, { m: 0.76 })))
        : MONO.map((k) => lum(accents[col - 2] ?? accents[0], k))
  const tint = col <= 1 ? '#E7E7E7' : lum(accents[col - 2] ?? accents[0], { t: 0.8 })
  return {
    palette,
    seriesLine: row === 1 ? 'white' : row === 3 || row === 4 || row === 5 ? 'darker' : null,
    seriesGradient: gradient,
    chartFill: row === 5 ? '#000000' : null,
    chartBorder: row === 4 ? '#868686' : null,
    plotFill: row === 4 ? tint : row === 5 ? '#3F3F3F' : null,
    fontColor: row === 5 ? '#FFFFFF' : null,
  }
}

/** A theme with a chart style's colours and backdrop. */
export function applyStyle(theme: ChartTheme, style: number): ChartTheme {
  const look = styleLook(style, theme.palette)
  return {
    ...theme,
    palette: look.palette,
    seriesLine: look.seriesLine,
    seriesGradient: look.seriesGradient,
    ...(look.chartFill ? { chartFill: look.chartFill } : {}),
    ...(look.chartBorder ? { chartBorder: look.chartBorder } : {}),
    ...(look.plotFill ? { plotFill: look.plotFill } : {}),
    ...(look.fontColor ? { fontColor: look.fontColor } : {}),
  }
}

/** DrawingML shade (× m) / tint (toward white by t), per channel in linear RGB. */
export function lum(hex: string, k: { m: number } | { t: number }): string {
  const n = parseInt(hex.replace('#', ''), 16)
  const out = [(n >> 16) & 255, (n >> 8) & 255, n & 255].map((c) => {
    const lin = toLinear(c / 255)
    const v = 'm' in k ? lin * k.m : lin + (1 - lin) * k.t
    return Math.round(fromLinear(Math.max(0, Math.min(1, v))) * 255)
  })
  return '#' + out.map((v) => v.toString(16).padStart(2, '0')).join('').toUpperCase()
}

/** The style gradient of a series colour (Office 2007 theme fill): tint 50 % · satMod 300 % at the top → shade 94 % · satMod 135 % at the bottom. */
export function styleGradient(c: string): { offset: number; color: string }[] {
  const top = satMod(lum(c, { t: 0.5 }), 3)
  const bottom = satMod(lum(c, { m: 0.94 }), 1.35)
  // the theme's gradient has three stops, which PowerPoint blends in sRGB; the
  // sRGB midpoint keeps this two-colour fit out of the linear two-stop rule
  const mid = '#' + [1, 3, 5].map((i) => Math.round((parseInt(top.slice(i, i + 2), 16) + parseInt(bottom.slice(i, i + 2), 16)) / 2).toString(16).padStart(2, '0')).join('').toUpperCase()
  return [
    { offset: 0, color: top },
    { offset: 0.5, color: mid },
    { offset: 1, color: bottom },
  ]
}

/** HSL saturation × k (DrawingML satMod). */
export function satMod(hex: string, k: number): string {
  const n = parseInt(hex.replace('#', ''), 16)
  const [r, g, b] = [(n >> 16) & 255, (n >> 8) & 255, n & 255].map((v) => v / 255)
  const max = Math.max(r, g, b)
  const min = Math.min(r, g, b)
  const l = (max + min) / 2
  if (max === min) return hex.toUpperCase()
  const d = max - min
  const sat = Math.min(1, (l > 0.5 ? d / (2 - max - min) : d / (max + min)) * k)
  const h = (max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4) / 6
  const q = l < 0.5 ? l * (1 + sat) : l + sat - l * sat
  const p = 2 * l - q
  const f = (t: number) => {
    const u = ((t % 1) + 1) % 1
    return u < 1 / 6 ? p + (q - p) * 6 * u : u < 1 / 2 ? q : u < 2 / 3 ? p + (q - p) * (2 / 3 - u) * 6 : p
  }
  return '#' + [f(h + 1 / 3), f(h), f(h - 1 / 3)].map((v) => Math.round(v * 255).toString(16).padStart(2, '0')).join('').toUpperCase()
}

const toLinear = (c: number) => (c <= 0.04045 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4)
const fromLinear = (c: number) => (c <= 0.0031308 ? c * 12.92 : 1.055 * c ** (1 / 2.4) - 0.055)
