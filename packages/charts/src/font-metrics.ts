/**
 * font-metrics.ts — a font's single-line height, as Office lays text out.
 *
 * PowerPoint sizes a text line by the font's Windows metrics (GDI's
 * `tmHeight + tmExternalLeading`):
 *
 *   (usWinAscent + usWinDescent + max(0, hhea.lineGap − (win − hhea))) / unitsPerEm
 *
 * — Calibri 1.2207 em, Arial / Times New Roman 1.1499 em. The chart layout
 * constants (axis label bands, title bands, legend rows) were measured on
 * PowerPoint with Unifont, whose line is exactly 1 em; every other font makes
 * those bands taller by `(lineHeight − 1) × fontSize`.
 *
 * The values below are computed from the font files with the formula above.
 * A family not listed counts as 1 em (the measured Unifont layout, unchanged);
 * `registerFontLineHeight` adds one.
 */

const LINE_HEIGHT = new Map<string, number>(
  Object.entries({
    unifont: 1,
    calibri: 1.2207,
    'calibri light': 1.2207,
    aptos: 1.2847,
    'aptos narrow': 1.2847,
    'aptos display': 1.2847,
    arial: 1.1499,
    'arial narrow': 1.1323,
    'times new roman': 1.1499,
    georgia: 1.1362,
    verdana: 1.2153,
    tahoma: 1.207,
    'trebuchet ms': 1.1611,
    cambria: 1.1724,
    'courier new': 1.1328,
    garamond: 1.125,
    corbel: 1.2207,
    candara: 1.2207,
    consolas: 1.1709,
    constantia: 1.2207,
    helvetica: 1.1753,
    roboto: 1.2002,
  }),
)

/** The first family of a CSS-style list, unquoted and lower-cased. */
function familyKey(family: string): string {
  return (family.split(',')[0] ?? '').trim().replace(/^["']|["']$/g, '').toLowerCase()
}

/**
 * Single-line height of `family` in em, as Office lays it out. Unknown
 * families (and none) → 1.
 */
export function fontLineHeight(family?: string): number {
  if (!family) return 1
  return LINE_HEIGHT.get(familyKey(family)) ?? 1
}

/** Teach the layout a family's line height (em), e.g. one computed from its font file. */
export function registerFontLineHeight(family: string, em: number): void {
  if (Number.isFinite(em) && em > 0) LINE_HEIGHT.set(familyKey(family), em)
}

/** How much taller than Unifont's 1 em line one line of `family` at `fontSize` is, pt. */
export function extraLine(fontSize: number, family?: string): number {
  return (fontLineHeight(family) - 1) * fontSize
}
