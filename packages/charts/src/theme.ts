/**
 * theme.ts — the palette + text + axis colors a chart renders with.
 *
 * The `chart` package does NOT parse presentation themes. The caller resolves
 * accent colors / the minor-latin font from wherever it keeps them and passes
 * a flat `ChartTheme` in. `DEFAULT_THEME` is Office 2013+ so a chart looks
 * right with zero configuration.
 */

export interface ChartTheme {
  /** accent1..accent6, cycled per series; `'accentN'` in a spec resolves here. */
  palette: string[]
  fontFamily: string
  /**
   * Chart-wide font size, pt (= the chartSpace `c:txPr` size). When set it
   * replaces every per-element default (title / legend / axis / data labels),
   * exactly like PowerPoint; an element's own `txPr.fontSize` still wins.
   */
  fontSize?: number
  /** Default text color (labels, legend, titles). */
  fontColor: string
  /** Axis line + tick color. */
  axisColor: string
  /** Major gridline color. */
  gridColor: string
  /** chartSpace fill; `null` = transparent. */
  chartFill: string | null
  /** plotArea fill; `null` = transparent. */
  plotFill: string | null
}

export const DEFAULT_THEME: ChartTheme = {
  palette: ['#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47'],
  fontFamily: 'Arial',
  fontColor: '#595959',
  axisColor: '#BFBFBF',
  // PowerPoint 2016+ default major gridline colour (bg1 lumMod 85 %).
  gridColor: '#D9D9D9',
  chartFill: '#FFFFFF',
  plotFill: null,
}

/** Series index → palette color, cycling with tint/shade beyond `palette.length`. */
export function seriesColor(theme: ChartTheme, i: number): string {
  const base = theme.palette[i % theme.palette.length] ?? '#4472C4'
  const cycle = Math.floor(i / theme.palette.length)
  if (cycle === 0) return base
  // Office cycles: 2nd pass = 60% lighter, 3rd = 25% darker, then repeat-ish.
  const amt = cycle % 2 === 1 ? 0.6 : -0.25
  return shift(base, amt)
}

/** Resolve `'accentN'` / `#rrggbb` against the theme. */
export function resolveColor(theme: ChartTheme, color: string): string {
  const m = /^accent([1-6])$/.exec(color)
  if (m) return theme.palette[Number(m[1]) - 1] ?? '#4472C4'
  return color
}

/** Lighten (amt>0, toward white) or darken (amt<0, toward black) a hex color. */
export function shift(hex: string, amt: number): string {
  const c = parse(hex)
  if (!c) return hex
  const t = amt < 0 ? 0 : 255
  const p = Math.abs(amt)
  const mix = (v: number) => Math.round(v + (t - v) * p)
  return '#' + [mix(c[0]), mix(c[1]), mix(c[2])].map((v) => v.toString(16).padStart(2, '0')).join('')
}

function parse(hex: string): [number, number, number] | null {
  const m = /^#?([0-9a-f]{6})$/i.exec(hex.trim())
  if (!m) return null
  const n = parseInt(m[1], 16)
  return [(n >> 16) & 255, (n >> 8) & 255, n & 255]
}
