/**
 * paint/marks/pie.ts — pie / doughnut marks + slice labels.
 *
 * `model.series` holds the ring(s): one for a pie or single-ring doughnut,
 * N (inner→outer) for a multi-ring doughnut. The hole→outer band is split into
 * equal-width rings; slices get a thin white separator (PowerPoint default).
 * Labels sit just outside the outermost ring; `centerText` fills the hole.
 * Outside-label collision avoidance is a later refinement.
 */
import type { Box } from 'core/geometry/types.js'
import { pieSlices, type PieSlice } from 'core/geometry/arc.js'
import { makeFormatter } from '../../format.js'
import type { MeasureText, MeasuredText } from '../../measure/text.js'
import type { Paint, Stroke, Surface, TextRunLike } from '../../surface/types.js'
import type { ChartModel } from '../../resolve.js'
import { DEFAULTS } from '../../spec.js'

const LABEL_GAP = 12
const SEPARATOR = { paint: { kind: 'solid' as const, color: '#FFFFFF' }, width: 1 }

export function drawPie(model: ChartModel, surface: Surface, plot: Box, measure: MeasureText): void {
  const pie = model.pie
  const rings = model.series
  if (!pie || rings.length === 0) return

  const outer = rings[rings.length - 1]
  const outerVals = outer.values.map((v) => (v == null || !Number.isFinite(v) ? 0 : v))

  const labels = pie.dLbls
  const showLabels =
    !!labels && !!(labels.showVal || labels.showPercent || labels.showCatName || labels.showSerName)
  const labelFont: Omit<TextRunLike, 'text'> = {
    fontFamily: labels?.txPr?.fontFamily ?? model.theme.fontFamily,
    fontSize: labels?.txPr?.fontSize ?? (model.theme.fontSize ?? DEFAULTS.labelFontSize),
    bold: labels?.txPr?.bold,
    italic: labels?.txPr?.italic,
    color: labels?.txPr?.color ?? model.theme.fontColor,
  }
  const fmt = makeFormatter(labels?.numFmt)
  const sep = labels?.separator ?? ' '
  const outerTotal = outerVals.reduce((a, b) => a + (b > 0 ? b : 0), 0) || 1
  const labelText = (i: number, v: number): string => {
    if (!showLabels) return ''
    const parts: string[] = []
    if (labels!.showCatName) parts.push(String(model.categories[i] ?? ''))
    if (labels!.showVal) parts.push(fmt(v))
    if (labels!.showPercent) parts.push(Math.round((Math.max(v, 0) / outerTotal) * 100) + '%')
    return parts.join(sep)
  }
  const measuredLabels = outerVals.map((v, i) => {
    // a hidden slice (`dPt` fill 'none' — the gauge remainder) gets no label
    const t = outer.pointFills?.[i] === null ? '' : labelText(i, v)
    return t ? measure([{ text: t, ...labelFont }]) : null
  })
  const maxLabelW = measuredLabels.reduce((m, x) => Math.max(m, x?.w ?? 0), 0)
  // widest explosion pulls the ring (and its labels) outward too
  const maxExplode = pie.explodeByRing.reduce(
    (mx, ring) => Math.max(mx, ...ring, 0),
    0,
  )

  const half = Math.min(plot.w, plot.h) / 2
  // the pie fills its (square) plot area exactly — `paintChart` already shrank
  // that square when data labels need room around it
  const margin = 0
  const cx = plot.x + plot.w / 2
  const cy = plot.y + plot.h / 2
  const outerR = (half - margin) / (1 + maxExplode)
  if (outerR <= 0) return
  const holeR = pie.holeSize > 0 ? (outerR * pie.holeSize) / 100 : 0
  const bandW = (outerR - holeR) / rings.length

  rings.forEach((ring, ri) => {
    const ringInner = holeR + ri * bandW
    const ringOuter = holeR + (ri + 1) * bandW
    const vals = ring.values.map((v) => (v == null || !Number.isFinite(v) ? 0 : v))
    const slices = pieSlices({
      values: vals,
      cx,
      cy,
      outerR: ringOuter,
      innerR: ringInner,
      startAngle: pie.firstSliceAng,
      explode: pie.explodeByRing[ri],
    })
    // slice outline: the series' `spPr.line` (`'none'` → no separator), else a thin white one
    const stroke = ring.line === null ? undefined : (ring.line ?? SEPARATOR)
    for (const sl of slices) {
      const point = ring.pointFills?.[sl.index]
      if (point === null) continue // `fill: 'none'` — leave the slice empty
      const fill: Paint =
        point ?? (pie.varyColors ? { kind: 'solid', color: pie.sliceColors[sl.index] ?? '#4472C4' } : ring.fill)
      // A gradient spans the slice's own AXIS-ALIGNED bounding box (SVG
      // objectBoundingBox) and is NOT turned with the slice: PowerPoint 16.x
      // ignores `a:gradFill/@rotWithShape` on chart points (its PDF export
      // shades each slice with `Coords` = that slice's bbox, `rotWithShape` 0
      // and 1 identical). A thin wedge spans its bbox corner to corner, so a
      // 270° gauge needle still runs white (centre) → navy (tip) at any angle.
      // a point's own `dPt/spPr/a:ln` wins over the series outline
      const own = ring.pointLines?.[sl.index]
      surface.path(sl.path, { fill, stroke: own === null ? undefined : (own ?? stroke) })
    }

    // labels only on the outermost ring
    if (showLabels && ri === rings.length - 1) {
      const pos = labels?.position
      // valid `c:dLblPos` values for pie/doughnut: ctr, inEnd, outEnd, bestFit
      // (`inBase` is bar/column only). No position = best fit, which PowerPoint
      // resolves to INSIDE the slice, against the rim — or, on a doughnut, to
      // the middle of the ring.
      const ring1 = holeR > 0
      if (pos === 'ctr' || (ring1 && pos !== 'outEnd')) {
        drawInsideLabels(surface, slices, measuredLabels, { cx, cy, radius: (ringInner + ringOuter) / 2 })
      } else if (pos !== 'outEnd') {
        drawInsideLabels(surface, slices, measuredLabels, { cx, cy, rim: ringOuter, fontSize: labelFont.fontSize ?? DEFAULTS.labelFontSize })
      } else {
        drawOuterLabels(surface, slices, measuredLabels, {
          cx,
          cy,
          ringOuter,
          explode: pie.explodeByRing[ri] ?? [],
          // outside labels may use the ring `paintChart` left around the
          // shrunk plot square (side / 1.15 → 7.5 % on every side)
          top: plot.y - plot.h * 0.075 + 1,
          bottom: plot.y + plot.h * 1.075 - 1,
          leader: { paint: { kind: 'solid', color: model.theme.axisColor }, width: 1 },
        })
      }
    }
  })

  // centre text in the hole
  if (pie.centerText && holeR > 6) {
    const m = measure(pie.centerText.runs, { maxWidth: holeR * 1.7, align: 'c', wrap: true })
    surface.text(m.layout, { x: cx - (holeR * 1.7) / 2, y: cy - m.h / 2 })
  }
}

// ── outside-label placement with per-side vertical de-collision + leaders ──

interface LabelOpts {
  cx: number
  cy: number
  ringOuter: number
  explode: number[]
  top: number
  bottom: number
  leader: Stroke
}

interface Placed {
  m: MeasuredText
  side: 'l' | 'r'
  /** ring-edge point the leader starts from */
  anchor: { x: number; y: number }
  /** x of the label edge nearest the centre (leader endpoint / text origin side) */
  edgeX: number
  idealY: number
  y: number
}

/** `ctr` / `inEnd` — centered on each slice's own midpoint at a fixed radius, no leader. */
function drawInsideLabels(
  surface: Surface,
  slices: PieSlice[],
  measured: (MeasuredText | null)[],
  /** `radius`: label centres on that circle. `rim`: label boxes tucked just inside it. */
  o: { cx: number; cy: number; radius?: number; rim?: number; fontSize?: number },
): void {
  for (const sl of slices) {
    const m = measured[sl.index]
    if (!m) continue
    const dx = Math.sin(sl.midAngle)
    const dy = -Math.cos(sl.midAngle)
    // against the rim: the box's far side stops 4 pt short of the circle
    // (measured on PowerPoint 16.93 — a 12 pt "50%" ends 3.8 pt inside)
    const radius =
      o.radius ?? o.rim! - 4 - (Math.abs(dx) * m.w) / 2 - (Math.abs(dy) * (o.fontSize ?? m.h)) / 2
    const x = o.cx + radius * dx
    const y = o.cy + radius * dy
    surface.text(m.layout, { x: x - m.w / 2, y: y - m.h / 2 })
  }
}

function drawOuterLabels(
  surface: Surface,
  slices: PieSlice[],
  measured: (MeasuredText | null)[],
  o: LabelOpts,
): void {
  const lr = o.ringOuter + LABEL_GAP
  const items: Placed[] = []

  for (const sl of slices) {
    const m = measured[sl.index]
    if (!m) continue
    const off = (o.explode[sl.index] ?? 0) * o.ringOuter
    const ax = o.cx + (off + o.ringOuter) * Math.sin(sl.midAngle)
    const ay = o.cy - (off + o.ringOuter) * Math.cos(sl.midAngle)
    const lx = o.cx + (off + lr) * Math.sin(sl.midAngle)
    const ly = o.cy - (off + lr) * Math.cos(sl.midAngle)
    const side: 'l' | 'r' = Math.sin(sl.midAngle) < -0.02 ? 'l' : 'r'
    items.push({
      m,
      side,
      anchor: { x: ax, y: ay },
      edgeX: side === 'l' ? lx : lx,
      idealY: ly,
      y: ly - m.h / 2,
    })
  }

  for (const side of ['l', 'r'] as const) {
    const group = items.filter((it) => it.side === side).sort((a, b) => a.idealY - b.idealY)
    // clamp to plot box
    for (const it of group) {
      it.y = Math.min(o.bottom - it.m.h, Math.max(o.top, it.idealY - it.m.h / 2))
    }
    // push overlapping labels downward
    for (let i = 1; i < group.length; i++) {
      const prev = group[i - 1]
      const minY = prev.y + prev.m.h + 3
      if (group[i].y < minY) group[i].y = minY
    }
    // if the stack overflows the bottom, shift the whole group up
    const last = group[group.length - 1]
    if (last) {
      const over = last.y + last.m.h - o.bottom
      if (over > 0) for (const it of group) it.y -= over
    }

    for (const it of group) {
      const cyLbl = it.y + it.m.h / 2
      const textX = it.side === 'l' ? it.edgeX - it.m.w : it.edgeX
      surface.text(it.m.layout, { x: textX, y: it.y })
      // leader line only when the label was nudged off its ideal spot
      if (Math.abs(cyLbl - it.idealY) > 3) {
        const elbowX = it.side === 'l' ? it.edgeX + 3 : it.edgeX - 3
        surface.polyline(
          [it.anchor, { x: elbowX, y: cyLbl }, { x: it.edgeX, y: cyLbl }],
          o.leader,
        )
      }
    }
  }
}
