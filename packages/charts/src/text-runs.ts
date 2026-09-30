/**
 * text-runs.ts — `string | RichText` (+ txPr + theme) → resolved `TextRunLike[]`.
 * Shared by title and axis-title resolution.
 */
import type { RichText, TextProps } from './spec.js'
import type { ChartTheme } from './theme.js'
import type { TextRunLike } from './surface/types.js'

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
  const base = {
    fontFamily: txPr?.fontFamily ?? theme.fontFamily,
    fontSize: txPr?.fontSize ?? def.fontSize,
    bold: txPr?.bold ?? def.bold ?? false,
    italic: txPr?.italic ?? def.italic ?? false,
    color: txPr?.color ?? theme.fontColor,
  }
  if (typeof text === 'string') return [{ text, ...base }]
  return (text as RichText).map((r) => ({
    text: r.text,
    fontFamily: r.props?.fontFamily ?? base.fontFamily,
    fontSize: r.props?.fontSize ?? base.fontSize,
    bold: r.props?.bold ?? base.bold,
    italic: r.props?.italic ?? base.italic,
    color: r.props?.color ?? base.color,
  }))
}
