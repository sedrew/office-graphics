/**
 * paint/parts/label-content.ts — what a data label says and how its box looks.
 *
 * `pointDl` merges a point's `c:dLbl` over its series' / plot's `c:dLbls`;
 * `labelText` builds the text (its own `tx` — a string, rich text whose
 * `a:fld` fields take the point's values, or a `strRef`'s cached cell — else
 * the shown parts in Office's order: label-range cell, series name, category,
 * value, percent, bubble size, joined by the separator); `labelLook` turns
 * `spPr` / `showLegendKey` / `shape` into a frame and a key. Measured on PowerPoint 16.93 (`tests/three-d`, set `labels`): a framed
 * label is its text plus the default insets (3 pt left / right, 1.5 pt top /
 * bottom); the legend key is a 5.5 pt square, 5 pt before the text.
 */
import type { DataLabels, LabelField, LabelShape, LabelText } from '../../spec.js'
import type { Paint, Stroke, TextRunLike } from '../../surface/types.js'
import { hex } from '../../theme.js'

export type PointDl = DataLabels

/** The effective labels of point `idx` (its `c:dLbl` over `base`); null = no label. */
export function pointDl(base: DataLabels | null | undefined, idx: number): PointDl | null {
  if (!base || base.delete) return null
  const own = base.points?.find((p) => p.idx === idx)
  if (own?.delete) return null
  const dl: PointDl = own ? { ...base, ...own } : base
  return shows(dl) || dl.tx != null ? dl : null
}

const shows = (d: DataLabels) => !!(d.showVal || d.showPercent || d.showCatName || d.showSerName || d.showBubbleSize || d.showDataLabelsRange)

/** Does a series show any label (on some point)? */
export function anyLabels(base: DataLabels | null | undefined): boolean {
  if (!base || base.delete) return false
  return shows(base) || base.tx != null || !!base.points?.some((p) => !p.delete && (p.tx != null || shows(p)))
}

export interface LabelFacts {
  series: string
  category: string
  value: string
  percent?: string
  bubble?: string
  /** `c15:datalabelsRange` — this point's cell. */
  range?: string
  /** Scatter / bubble: the formatted x. */
  x?: string
}

/** A field's text for this point (undefined: not known → the run's cached text). */
function fieldText(f: LabelField, facts: LabelFacts): string | undefined {
  switch (f) {
    case 'value':
    case 'yValue':
      return facts.value
    case 'xValue':
      return facts.x ?? facts.category
    case 'seriesName':
      return facts.series
    case 'categoryName':
      return facts.category
    case 'percentage':
      return facts.percent
    case 'bubbleSize':
      return facts.bubble
    case 'cellRange':
      return facts.range
  }
}

/** The text of a label's own `tx`, as runs. */
function ownText(tx: LabelText, f: LabelFacts, font: Omit<TextRunLike, 'text'>): TextRunLike[] {
  if (typeof tx === 'string') return [{ text: tx, ...font }]
  if (!Array.isArray(tx)) return [{ text: tx.strRef.cache, ...font }]
  return tx.map((r) => ({
    text: (r.field ? fieldText(r.field, f) : undefined) ?? r.text,
    fontFamily: r.props?.fontFamily ?? font.fontFamily,
    fontSize: r.props?.fontSize ?? font.fontSize,
    bold: r.props?.bold ?? font.bold,
    italic: r.props?.italic ?? font.italic,
    color: hex(r.props?.color) ?? font.color,
  }))
}

/** The label's text runs: its own `tx`, else the shown parts joined by `separator` (default `", "`). */
export function labelText(dl: PointDl, f: LabelFacts, font: Omit<TextRunLike, 'text'>): TextRunLike[] {
  if (dl.tx != null) return ownText(dl.tx, f, font)
  const parts: string[] = []
  if (dl.showDataLabelsRange && f.range) parts.push(f.range)
  if (dl.showSerName) parts.push(f.series)
  if (dl.showCatName) parts.push(f.category)
  if (dl.showVal) parts.push(f.value)
  if (dl.showPercent && f.percent != null) parts.push(f.percent)
  if (dl.showBubbleSize && f.bubble != null) parts.push(f.bubble)
  const text = parts.join(dl.separator ?? ', ')
  return text ? [{ text, ...font }] : []
}

export interface LabelLook {
  /** `spPr`: the box is drawn (fill / outline) and the text sits inside its insets. */
  frame: { fill?: Paint; stroke?: Stroke } | null
  /** `showLegendKey`: the series' colour as a small square before the text. */
  key: string | null
  /** `c15:spPr` geometry of the frame (default a rectangle). */
  shape?: LabelShape
}

/** Default label insets, pt (`a:bodyPr` lIns / rIns 38100, tIns / bIns 19050 EMU). */
export const LABEL_INSET = { x: 3, y: 1.5 }
export const LABEL_KEY = 5.5
export const LABEL_KEY_GAP = 5

/** The extra room a label takes around its text: [left, top, right, bottom]. */
export function labelPad(look: LabelLook | null): [number, number, number, number] {
  const fx = look?.frame ? LABEL_INSET.x : 0
  const fy = look?.frame ? LABEL_INSET.y : 0
  const k = look?.key ? LABEL_KEY + LABEL_KEY_GAP : 0
  return [fx + k, fy, fx, fy]
}
