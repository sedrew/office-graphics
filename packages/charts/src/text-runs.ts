/**
 * text-runs.ts — `string | RichText` (+ txPr + theme) → resolved `TextRunLike[]`.
 * Shared by title and axis-title resolution.
 */
import type { RichText, TextProps } from './spec.js'
import type { ChartTheme } from './theme.js'
import type { TextRunLike } from './surface/types.js'
import { hex } from './theme.js'

export interface RunDefaults {
  fontSize: number
  bold?: boolean
  italic?: boolean
}

export function runsFrom(
  text: string | RichText,
  txPr: TextProps | undefined,
  theme: ChartTheme,
  def: RunDefaults,
): TextRunLike[] {
  // bold / italic left undefined inherit the chart's (`c:chartSpace/c:txPr`) at paint time
  const base: Omit<TextRunLike, 'text'> = {
    fontFamily: txPr?.fontFamily ?? theme.fontFamily,
    fontSize: txPr?.fontSize ?? def.fontSize,
    bold: txPr?.bold ?? def.bold,
    italic: txPr?.italic ?? def.italic,
    color: hex(txPr?.color) ?? theme.fontColor,
    ...decoration(txPr),
  }
  if (typeof text === 'string') return [{ text, ...base }]
  return (text as RichText).map((r) => ({
    ...base,
    text: r.text,
    fontFamily: r.props?.fontFamily ?? base.fontFamily,
    fontSize: r.props?.fontSize ?? base.fontSize,
    bold: r.props?.bold ?? base.bold,
    italic: r.props?.italic ?? base.italic,
    color: hex(r.props?.color) ?? base.color,
    ...decoration(r.props),
  }))
}

/** The run-level text effects of a `TextProps` (underline, strike, baseline, caps, spacing). */
export function decoration(p: TextProps | undefined): Partial<TextRunLike> {
  if (!p) return {}
  const out: Partial<TextRunLike> = {}
  if (p.underline != null) out.underline = p.underline
  if (p.strike != null) out.strike = p.strike
  if (p.baseline) out.baseline = p.baseline
  if (p.caps && p.caps !== 'none') out.caps = p.caps
  if (p.spacing) out.spacing = p.spacing
  return out
}
