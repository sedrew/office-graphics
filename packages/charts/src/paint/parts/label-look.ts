/**
 * paint/parts/label-look.ts — a data label's font and look from its merged
 * `c:dLbls` / `c:dLbl`: frame (`spPr`), legend key, shape (`c15:spPr`), the
 * manual offset / size in pt (`manualLayout` x / y, `c15:layout` w / h — both
 * fractions of the chart) and the leader stroke.
 */
import type { DataLabels } from '../../spec.js'
import { DEFAULTS } from '../../spec.js'
import type { ChartTheme } from '../../theme.js'
import { hex } from '../../theme.js'
import type { Stroke } from '../../surface/types.js'
import { resolveFill, resolveLine } from '../../resolve.js'
import type { LabelSpec } from './data-labels.js'

export function labelFont(dl: DataLabels, theme: ChartTheme) {
  return {
    fontFamily: dl.txPr?.fontFamily ?? theme.fontFamily,
    fontSize: dl.txPr?.fontSize ?? (theme.fontSize ?? DEFAULTS.labelFontSize),
    bold: dl.txPr?.bold,
    italic: dl.txPr?.italic,
    color: hex(dl.txPr?.color) ?? theme.fontColor,
  }
}

/** The leader stroke: `leaderLines`' own line, else a thin line in the axis colour; `'none'` = no leader. */
function leaderOf(dl: DataLabels, theme: ChartTheme): { leader?: Stroke } {
  const own = dl.leaderLines ? resolveLine(dl.leaderLines, theme.axisColor, theme) : undefined
  if (own === null) return {}
  return { leader: own ?? { paint: { kind: 'solid', color: theme.axisColor }, width: 0.75 } }
}

/** A label's look and its `layout` / leader: frame, key, shape, offset / size in pt, leader stroke. */
export function labelExtras(
  dl: DataLabels,
  theme: ChartTheme,
  keyColor: string,
  pie: boolean,
  chartSize: { w: number; h: number },
): Omit<LabelSpec, 'runs' | 'position' | 'maxWidth'> {
  const fill = dl.spPr?.fill && dl.spPr.fill !== 'none' ? resolveFill(dl.spPr.fill, '#FFFFFF', theme) : undefined
  const stroke = dl.spPr ? (resolveLine(dl.spPr.line, '#000000', theme) ?? undefined) : undefined
  const L = dl.layout
  // leader lines: `c:showLeaderLines` on a pie (default on), `c15:showLeaderLines` elsewhere (default off)
  const leaderOn = pie ? dl.showLeaderLines !== false : dl.showLeaderLines === true
  return {
    rotation: dl.txPr?.rotation,
    look: { frame: fill || stroke ? { fill, stroke } : null, key: dl.showLegendKey ? keyColor : null, ...(dl.shape ? { shape: dl.shape } : {}) },
    ...(L && (L.x || L.y) ? { offset: { dx: (L.x ?? 0) * chartSize.w, dy: (L.y ?? 0) * chartSize.h } } : {}),
    ...(L?.w && L?.h ? { size: { w: L.w * chartSize.w, h: L.h * chartSize.h } } : {}),
    ...(leaderOn ? leaderOf(dl, theme) : {}),
  }
}
