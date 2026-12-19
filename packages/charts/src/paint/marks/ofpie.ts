/**
 * paint/marks/ofpie.ts — pie of pie / bar of pie (`c:ofPieChart`).
 *
 * Measured on PowerPoint 16.93: the main pie and the second plot sit side by
 * side, together as wide as the plot area (or as tall as it allows), centred;
 * the second pie's diameter — or the bar's height — is `secondSize` % of the
 * main pie's, the bar is `secondSize` % of the main radius wide, and the gap
 * is (gapWidth/100) · ⅔ of the second plot's width. The main pie's combined
 * slice is centred on 3 o'clock with the kept points following it clockwise;
 * the second pie starts at the same angle, the bar stacks its points from the top.
 */
import type { Box } from '@office-graphics/core/geometry/types.js'
import { pieSlices, polar } from '@office-graphics/core/geometry/arc.js'
import { makeFormatter } from '../../format.js'
import type { MeasureText, MeasuredText } from '../../measure/text.js'
import type { Paint, Surface, TextRunLike } from '../../surface/types.js'
import type { ChartModel } from '../../resolve.js'
import { DEFAULTS } from '../../spec.js'
import { drawInsideLabels } from './pie.js'
import { point, scoped } from '../anim.js'
import { hex } from '../../theme.js'

const SEPARATOR = { paint: { kind: 'solid' as const, color: '#FFFFFF' }, width: 1 }
const DEG = Math.PI / 180

export function drawOfPie(model: ChartModel, surface: Surface, plot: Box, measure: MeasureText): void {
  const pie = model.pie
  const op = pie?.ofPie
  const ring = model.series[0]
  if (!pie || !op || !ring) return
  const vals = ring.values.map((v) => (v == null || !Number.isFinite(v) ? 0 : Math.max(0, v)))
  const total = vals.reduce((a, b) => a + b, 0)
  if (total <= 0) return
  const inSecond = new Set(op.second)
  const kept = vals.map((_, i) => i).filter((i) => !inSecond.has(i))
  const other = op.second.reduce((a, i) => a + vals[i], 0)

  // sizes: main radius R; the second plot is `w2` wide; the gap ⅔·g of that
  const s = op.secondSize / 100
  const g = op.gapWidth / 100
  const w2 = (R: number) => (op.type === 'pie' ? 2 * s * R : s * R)
  const R = Math.min(plot.w / (2 + (w2(1) * (1 + (2 * g) / 3))), plot.h / 2, op.type === 'pie' ? plot.h / (2 * s) : Infinity)
  if (!(R > 0)) return
  const W2 = w2(R)
  const gap = (2 / 3) * g * W2
  const x0 = plot.x + (plot.w - (2 * R + gap + W2)) / 2
  const cy = plot.y + plot.h / 2
  const cx = x0 + R

  const color = (i: number): Paint | null => {
    const pf = ring.pointFills?.[i]
    if (pf === null) return null
    return pf ?? (pie.varyColors ? { kind: 'solid', color: pie.sliceColors[i] ?? '#4472C4' } : ring.fill)
  }
  const stroke = ring.line === null ? undefined : (ring.line ?? SEPARATOR)

  // main pie: the kept points, then the combined slice — centred on 3 o'clock
  const otherSpan = (other / total) * 360
  const start = 90 + otherSpan / 2
  const main = pieSlices({ values: [...kept.map((i) => vals[i]), other], cx, cy, outerR: R, startAngle: start })
  for (const sl of main) {
    const isOther = sl.index === kept.length
    const fill = isOther ? ({ kind: 'solid', color: op.otherColor } as Paint) : color(kept[sl.index])
    // the combined slice stands for several points: a series part, not a point
    if (fill)
      if (isOther) scoped(surface, { role: 'series-extra', series: 0 }, () => surface.path(sl.path, { fill, stroke }))
      else point(surface, 0, kept[sl.index], () => surface.path(sl.path, { fill, stroke }))
  }

  // the second plot
  const secondVals = op.second.map((i) => vals[i])
  const secondTotal = secondVals.reduce((a, b) => a + b, 0) || 1
  const sx = x0 + 2 * R + gap
  let joins: [{ x: number; y: number }, { x: number; y: number }]
  let second: ReturnType<typeof pieSlices> = []
  if (op.type === 'pie') {
    const r2 = s * R
    const c2 = { x: sx + r2, y: cy }
    second = pieSlices({ values: secondVals, cx: c2.x, cy: c2.y, outerR: r2, startAngle: start })
    for (const sl of second) {
      const fill = color(op.second[sl.index])
      if (fill) point(surface, 0, op.second[sl.index], () => surface.path(sl.path, { fill, stroke }))
    }
    joins = [{ x: c2.x, y: c2.y - r2 }, { x: c2.x, y: c2.y + r2 }]
  } else {
    const h = 2 * s * R
    let y = cy - h / 2
    op.second.forEach((pi, k) => {
      const hk = (secondVals[k] / secondTotal) * h
      const fill = color(pi)
      const top = y
      if (fill) point(surface, 0, pi, () => surface.rect({ x: sx, y: top, w: W2, h: hk }, { fill, stroke }))
      y += hk
    })
    joins = [{ x: sx, y: cy - h / 2 }, { x: sx, y: cy + h / 2 }]
  }

  // series lines: the combined slice's edges → the second plot's top / bottom
  if (op.serLines && other > 0) {
    const top = polar(cx, cy, R, (start - otherSpan) * DEG)
    const bottom = polar(cx, cy, R, start * DEG)
    scoped(surface, { role: 'series-extra', series: 0 }, () => {
      surface.line(top, joins[0], op.serLines!)
      surface.line(bottom, joins[1], op.serLines!)
    })
  }

  // labels (inside, against the rim) on both plots
  const dl = pie.dLbls
  if (!dl || !(dl.showVal || dl.showPercent || dl.showCatName || dl.showSerName)) return
  const font: Omit<TextRunLike, 'text'> = {
    fontFamily: dl.txPr?.fontFamily ?? model.theme.fontFamily,
    fontSize: dl.txPr?.fontSize ?? (model.theme.fontSize ?? DEFAULTS.labelFontSize),
    bold: dl.txPr?.bold,
    italic: dl.txPr?.italic,
    color: hex(dl.txPr?.color) ?? model.theme.fontColor,
  }
  const fmt = makeFormatter(dl.numFmt)
  const text = (name: string, v: number) => {
    const parts: string[] = []
    if (dl.showCatName) parts.push(name)
    if (dl.showSerName) parts.push(ring.name)
    if (dl.showVal) parts.push(fmt(v))
    if (dl.showPercent) parts.push(Math.round((v / total) * 100) + '%')
    return measure([{ text: parts.join(dl.separator ?? ' '), ...font }])
  }
  const fs = font.fontSize ?? DEFAULTS.labelFontSize
  const mainLabels: (MeasuredText | null)[] = [
    ...kept.map((i) => text(String(model.categories[i] ?? ''), vals[i])),
    text('Other', other),
  ]
  drawInsideLabels(surface, main, mainLabels, { cx, cy, rim: R, fontSize: fs }, (k) => (k < kept.length ? kept[k] : null))
  if (op.type === 'pie') {
    const r2 = s * R
    drawInsideLabels(surface, second, op.second.map((i) => text(String(model.categories[i] ?? ''), vals[i])), { cx: sx + r2, cy, rim: r2, fontSize: fs }, (k) => op.second[k])
  }
}
