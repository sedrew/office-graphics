/**
 * theme.ts — the palette + text + axis colors a chart renders with.
 *
 * The `chart` package does NOT parse presentation themes. The caller resolves
 * accent colors / the minor-latin font from wherever it keeps them and passes
 * a flat `ChartTheme` in. `DEFAULT_THEME` is Office 2013+ so a chart looks
 * right with zero configuration.
 */

import { resolveColorSpec, type ColorContext, type ColorSpec } from '@office-graphics/core/color/index.js'
import { dashLengths } from '@office-graphics/core/shape/index.js'
import type { Line } from './spec.js'
import type { Stroke } from './surface/types.js'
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
  /** Chart-wide bold / italic (`c:chartSpace/c:txPr`) for text that doesn't say. */
  bold?: boolean
  italic?: boolean
  /** Axis line + tick color. */
  axisColor: string
  /** Major gridline color. */
  gridColor: string
  /** chartSpace fill; `null` = transparent. */
  chartFill: string | null
  /** A chart style's border around the chart area (`c:style` 33–40). */
  chartBorder?: string | null
  /** A chart style's default series outline (bars / areas). */
  seriesLine?: 'white' | 'darker' | null
  /** A chart style's default series fill: a vertical light → dark gradient. */
  seriesGradient?: boolean
  /** plotArea fill; `null` = transparent. */
  plotFill: string | null
  /**
   * The theme's other colours (`a:clrScheme`): `dk1` `lt1` `dk2` `lt2` `hlink`
   * `folHlink` — default the Office theme. The accents are `palette`.
   */
  scheme?: Partial<Record<'dk1' | 'lt1' | 'dk2' | 'lt2' | 'hlink' | 'folHlink', string>>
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

/** The chart theme as a DrawingML colour context (accents = the palette). */
export function colorContext(theme: ChartTheme, clrMap?: ColorContext['clrMap']): ColorContext {
  const p = theme.palette
  return {
    scheme: {
      ...theme.scheme,
      accent1: p[0], accent2: p[1], accent3: p[2], accent4: p[3], accent5: p[4], accent6: p[5],
    },
    clrMap,
  }
}

/** Resolve any colour (`#rrggbb`, `'accentN'`, `'tx1'`, an element with transforms …) against the theme → `#RRGGBB`. */
export function resolveColor(theme: ChartTheme, color: ColorSpec, clrMap?: ColorContext['clrMap']): string {
  if (typeof color === 'string' && color.startsWith('#') && color.length === 7) return color
  return resolveColorSpec(color, colorContext(theme, clrMap)).hex
}

/**
 * Every `color` in a spec resolved to `#RRGGBB` against the theme and the
 * colour map; a colour's own alpha (`alpha` transforms) folds into the field's
 * `alpha`. Run once on the way in, so the rest of the pipeline sees hex only.
 */
export function resolveSpecColors<T>(value: T, theme: ChartTheme, clrMap?: ColorContext['clrMap']): T {
  const ctx = colorContext(theme, clrMap)
  const walk = (v: unknown): unknown => {
    if (Array.isArray(v)) return v.map(walk)
    if (!v || typeof v !== 'object') return v
    const o = v as Record<string, unknown>
    const out: Record<string, unknown> = {}
    for (const k of Object.keys(o)) out[k] = k === 'color' ? o[k] : walk(o[k])
    const c = o.color
    if (c != null && (typeof c === 'object' || (typeof c === 'string' && !/^#[0-9a-f]{6}$/i.test(c)))) {
      const r = resolveColorSpec(c as ColorSpec, ctx)
      out.color = r.hex
      if (r.alpha < 1) out.alpha = ((o.alpha as number | undefined) ?? 1) * r.alpha
    }
    return out
  }
  return walk(value) as T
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

/**
 * A spec colour read after `resolveSpecColors` — it is `#RRGGBB` by then (an
 * unresolved one, e.g. from a direct painter call, falls back to the Office theme).
 */
export function hex(c: ColorSpec): string
export function hex(c: ColorSpec | undefined): string | undefined
export function hex(c: ColorSpec | undefined): string | undefined {
  if (c == null) return undefined
  return typeof c === 'string' && c.startsWith('#') ? c : resolveColorSpec(c).hex
}

/**
 * A spec `Line` → the surface's stroke: colour (or gradient) + alpha, width,
 * dash in pt (a preset scaled by the width), cap, join, miter limit,
 * compound, arrow ends. `color` / `width` are the defaults of the element.
 */
export function lineStroke(l: Line, color: string, width: number, theme: ChartTheme): Stroke {
  const w = l.width ?? width
  const paint: Stroke['paint'] = l.gradient
    ? { kind: 'linear', angle: l.gradient.angle, stops: l.gradient.stops.map((st) => ({ offset: st.offset, color: resolveColor(theme, st.color), ...(st.alpha != null ? { alpha: st.alpha } : {}) })) }
    : { kind: 'solid', color: l.color ? resolveColor(theme, l.color) : color, ...(l.alpha != null && l.alpha < 1 ? { alpha: l.alpha } : {}) }
  const dash = dashLengths(l.dash, w)
  return {
    paint,
    width: w,
    ...(dash.length ? { dash } : {}),
    ...(l.cap ? { cap: l.cap } : {}),
    ...(l.join ? { join: l.join } : {}),
    ...(l.miterLimit != null ? { miterLimit: l.miterLimit } : {}),
    ...(l.compound && l.compound !== 'sng' ? { compound: l.compound } : {}),
    ...(l.head && l.head.type !== 'none' ? { head: l.head } : {}),
    ...(l.tail && l.tail.type !== 'none' ? { tail: l.tail } : {}),
  }
}
