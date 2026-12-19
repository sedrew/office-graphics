/**
 * font-metrics.ts — how a font's vertical metrics size the chart's text bands,
 * as PowerPoint lays them out.
 *
 * Measured through PowerPoint's object model and PDF export (16.x, Mac) with
 * Unifont, Calibri, Aptos, Arial and Times New Roman at 12 and 18 pt. With the
 * font's `hhea` ascender `a`, descender `d` and line gap `g` (em; PowerPoint's
 * own copies of the fonts):
 *
 * - a legend entry is `a + d` tall — each legend row grows by `(a + d − 1)·fs`
 *   over Unifont's (`a + d` = 1);
 * - an axis' tick-label unit is `u = 5/6·a + 1/2·d` (Unifont: 19/24): a
 *   horizontal label row takes `u·fs`, the gap to the plot `u·fs − 4.5`;
 * - a title line is `a + d + g` (Unifont, oddly, 1.3) and its band one line + 3 pt.
 *
 * Unknown families keep Unifont's numbers — the layout every golden and the
 * PowerPoint layout gate were measured on. `registerFontMetrics` adds one.
 */

export interface FontMetrics {
  /** `hhea` ascender, em. */
  ascent: number
  /** `hhea` descender (positive), em. */
  descent: number
  /** `hhea` line gap, em. */
  lineGap: number
  /** A title line, em, where it is not `ascent + descent + lineGap`. */
  titleLine?: number
}

const UNIFONT: FontMetrics = { ascent: 0.875, descent: 0.125, lineGap: 0, titleLine: 1.3 }

/** `hhea` [ascender, descender, line gap], em — from the font files (PowerPoint's own copies where it ships one). */
const TABLE: Record<string, [number, number, number]> = {
  calibri: [0.9521, 0.2686, 0],
  'calibri light': [0.9521, 0.2686, 0],
  aptos: [0.939, 0.2817, 0],
  'aptos narrow': [0.939, 0.2817, 0],
  arial: [0.9053, 0.2119, 0.0327],
  'arial narrow': [0.9355, 0.2119, 0],
  'times new roman': [0.8911, 0.2163, 0],
  georgia: [0.917, 0.2192, 0],
  verdana: [1.0054, 0.21, 0],
  tahoma: [1.0005, 0.2065, 0],
  'trebuchet ms': [0.939, 0.2222, 0],
  cambria: [0.9502, 0.2222, 0],
  'courier new': [0.8325, 0.3003, 0],
  garamond: [0.8618, 0.2632, 0],
  corbel: [0.7437, 0.2563, 0.2075],
  candara: [0.7246, 0.2754, 0.2207],
  consolas: [0.7427, 0.2573, 0.1709],
  constantia: [0.751, 0.249, 0.2207],
  'century gothic': [1.0059, 0.2202, 0],
  'franklin gothic book': [0.9165, 0.2173, 0],
  'century schoolbook': [0.9858, 0.2163, 0],
  'book antiqua': [0.9233, 0.2822, 0],
  helvetica: [0.77, 0.23, 0],
  roboto: [0.9277, 0.2441, 0],
}

const METRICS = new Map<string, FontMetrics>([
  ['unifont', UNIFONT],
  ...Object.entries(TABLE).map(([k, [ascent, descent, lineGap]]): [string, FontMetrics] => [k, { ascent, descent, lineGap }]),
])

/** The first family of a CSS-style list, unquoted and lower-cased. */
function familyKey(family: string): string {
  return (family.split(',')[0] ?? '').trim().replace(/^["']|["']$/g, '').toLowerCase()
}

/** A family's metrics; unknown families (and none) → Unifont's. */
export function fontMetrics(family?: string): FontMetrics {
  return (family && METRICS.get(familyKey(family))) || UNIFONT
}

/** Teach the layout a family's `hhea` metrics (em), e.g. read from its font file. */
export function registerFontMetrics(family: string, m: FontMetrics): void {
  if ([m.ascent, m.descent, m.lineGap].every((v) => Number.isFinite(v) && v >= 0)) METRICS.set(familyKey(family), { ...m })
}

/** A legend entry's / tick label's line height, em (`ascent + descent`). */
export function fontLineHeight(family?: string): number {
  const m = fontMetrics(family)
  return m.ascent + m.descent
}

/** How much taller than Unifont's one line of `family` at `fontSize` is, pt (legend rows). */
export function extraLine(fontSize: number, family?: string): number {
  return (fontLineHeight(family) - 1) * fontSize
}

/** The tick-label unit `5/6·ascent + 1/2·descent`, em (Unifont 19/24). */
export function labelUnit(family?: string): number {
  const m = fontMetrics(family)
  return (5 / 6) * m.ascent + m.descent / 2
}

/** A title line, em: `ascent + descent + lineGap` (Unifont 1.3). */
export function titleLine(family?: string): number {
  const m = fontMetrics(family)
  return m.titleLine ?? m.ascent + m.descent + m.lineGap
}
