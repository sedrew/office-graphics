/**
 * paint/marks/pie.ts — pie / doughnut marks + slice labels.
 *
 * `model.series` holds the ring(s): one for a pie or single-ring doughnut,
 * N (inner→outer) for a multi-ring doughnut. The hole→outer band is split into
 * equal-width rings; slices get a thin white separator (PowerPoint default).
 * Labels go on the outermost ring, each point by its own `c:dLbl` merged over
 * the labels (`pointDl`): text, position (`ctr` / `inEnd` / `bestFit` inside,
 * `outEnd` outside), frame / key / shape, a manual offset (with a leader from
 * the slice's rim, `showLeaderLines`), a fixed size. `centerText` fills the hole.
 */
import type { Box, Pt } from '@office-graphics/core/geometry/types.js'
import { pieSlices, type PieSlice } from '@office-graphics/core/geometry/arc.js'
import { makeFormatter } from '../../format.js'
import type { MeasureText, MeasuredText } from '../../measure/text.js'
import type { Paint, Stroke, Surface, TextRunLike } from '../../surface/types.js'
import type { ChartModel } from '../../resolve.js'
import { DEFAULTS } from '../../spec.js'
import { pointDl, labelText } from '../parts/label-content.js'
import { labelFont as dlFont, labelExtras } from '../parts/label-look.js'
import { measureLabel, drawLabel, drawLeader, type LabelSpec } from '../parts/data-labels.js'
import { animating, background, point as animPoint, scoped } from '../anim.js'

const LABEL_GAP = 12
const SEPARATOR = { paint: { kind: 'solid' as const, color: '#FFFFFF' }, width: 1 }

/** One slice label ready to place: its outer size, and how to draw it into a box (offset applied there). */
export interface PieLabel {
  w: number
  h: number
  lines?: number
  spec?: LabelSpec
  draw: (box: Box, anchor: Pt) => void
}

export interface PieOpts {
  /** Wrap labels wider than this, pt (a fifth of the chart less the insets). */
  wrap?: number
  /** The chart's size, pt — `manualLayout` / `c15:layout` fractions are of it. */
  chart?: { w: number; h: number }
  /**
   * The chart's drawing box: pulled-out slices are held inside it (each
   * explosion cut to the largest whole percent that fits, as PowerPoint does).
   */
  bounds?: Box
}

export function drawPie(model: ChartModel, surface: Surface, plot: Box, measure: MeasureText, opts: PieOpts = {}): void {
  const pie = model.pie
  const rings = model.series
  if (!pie || rings.length === 0) return

  const outer = rings[rings.length - 1]
  const outerVals = outer.values.map((v) => (v == null || !Number.isFinite(v) ? 0 : v))

  const labels = pie.dLbls
  const outerTotal = outerVals.reduce((a, b) => a + (b > 0 ? b : 0), 0) || 1
  const sliceColor = (i: number): string => {
    const f = outer.pointFills?.[i] ?? (pie.varyColors ? { kind: 'solid' as const, color: pie.sliceColors[i] ?? '#4472C4' } : outer.fill)
    return f && f.kind === 'solid' ? f.color : outer.color
  }
  const labelItems: (PieLabel | null)[] = outerVals.map((v, i) => {
    // a hidden slice (`dPt` fill 'none' — the gauge remainder) gets no label
    if (outer.pointFills?.[i] === null) return null
    const dl = pointDl(labels, i)
    if (!dl) return null
    // no `c:separator`: PowerPoint breaks a pie label's parts onto lines (Office's pie default)
    const runs = labelText(
      dl.separator == null ? { ...dl, separator: '\n' } : dl,
      {
        series: outer.name,
        category: String(model.categories[i] ?? ''),
        value: makeFormatter(dl.numFmt)(v),
        percent: Math.round((Math.max(v, 0) / outerTotal) * 100) + '%',
        range: outer.labelRange?.[i] ?? undefined,
      },
      dlFont(dl, model.theme),
    )
    if (!runs.some((r) => r.text)) return null
    const spec: LabelSpec = { runs, position: dl.position ?? 'bestFit', maxWidth: opts.wrap, ...labelExtras(dl, model.theme, sliceColor(i), true, opts.chart ?? { w: 0, h: 0 }) }
    const { t, pad, m, lines } = measureLabel(measure, spec)
    return {
      w: m.w,
      h: m.h,
      lines,
      spec,
      draw: (b: Box, anchor: Pt) =>
        animPoint(surface, rings.length - 1, i, () => {
          const box = spec.offset ? { ...b, x: b.x + spec.offset.dx, y: b.y + spec.offset.dy } : b
          drawLabel(surface, t, box, spec, pad, anchor)
          if (spec.offset) drawLeader(surface, anchor, box, spec.leader)
        }),
    }
  })
  const showLabels = labelItems.some((x) => x != null)
  const labelFontSize = (labels && dlFont(labels, model.theme).fontSize) ?? DEFAULTS.labelFontSize
  const half = Math.min(plot.w, plot.h) / 2
  // the pie fills its (square) plot area exactly — `paintChart` already shrank
  // that square when data labels need room around it
  const margin = 0
  const cx = plot.x + plot.w / 2
  const cy = plot.y + plot.h / 2
  // PowerPoint 16.x: a series' own `c:explosion` shrinks the pie by 1 + that
  // explosion (automatic or manual layout); a point's `dPt` explosion keeps
  // the size and is cut to the largest whole percent at which the pulled-out
  // slice stays inside the chart (`fitExplosions`)
  const seriesExplode = Math.max(0, ...(pie.seriesExplodeByRing ?? []))
  const outerR = (half - margin) / (1 + seriesExplode)
  if (outerR <= 0) return
  const holeR = pie.holeSize > 0 ? (outerR * pie.holeSize) / 100 : 0
  const explodeByRing = opts.bounds
    ? fitExplosions(rings, pie.holeSize, pie.firstSliceAng, pie.explodeByRing, cx, cy, outerR, opts.bounds)
    : pie.explodeByRing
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
      explode: explodeByRing[ri],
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
      const draw = () => surface.path(sl.path, { fill, stroke: own === null ? undefined : (own ?? stroke) })
      if (!animating(surface)) draw()
      else {
        const off = (explodeByRing[ri]?.[sl.index] ?? 0) * ringOuter
        animPoint(surface, ri, sl.index, draw, {
          center: { x: cx + off * Math.sin(sl.midAngle), y: cy - off * Math.cos(sl.midAngle) },
          angles: [(sl.startAngle * 180) / Math.PI, (sl.endAngle * 180) / Math.PI],
          radius: [ringInner, ringOuter],
        })
      }
    }

    // labels only on the outermost ring, grouped by each point's position:
    // `ctr` (and any but `outEnd` on a doughnut) — the middle of the ring;
    // `inEnd` / `bestFit` (PowerPoint's best fit is inside, against the rim);
    // `outEnd` — outside, de-collided per side, with leaders
    if (showLabels && ri === rings.length - 1) {
      const ring1 = holeR > 0
      const mode = (it: PieLabel | null) => {
        const pos = it?.spec?.position
        return pos === 'ctr' || (ring1 && pos !== 'outEnd') ? 'mid' : pos !== 'outEnd' ? 'rim' : 'out'
      }
      const only = (k: string) => labelItems.map((it) => (it && mode(it) === k ? it : null))
      drawInsideLabels(surface, slices, only('mid'), { cx, cy, radius: (ringInner + ringOuter) / 2, ringOuter })
      drawInsideLabels(surface, slices, only('rim'), { cx, cy, rim: ringOuter, fontSize: labelFontSize, ringOuter })
      drawOuterLabels(surface, slices, only('out'), {
        cx,
        cy,
        ringOuter,
        explode: explodeByRing[ri] ?? [],
        // outside labels may use the ring `paintChart` left around the
        // shrunk plot square (side / 1.15 → 7.5 % on every side)
        top: plot.y - plot.h * 0.075 + 1,
        bottom: plot.y + plot.h * 1.075 - 1,
      })
    }
  })

  // centre text in the hole
  if (pie.centerText && holeR > 6) {
    const m = measure(pie.centerText.runs, { maxWidth: holeR * 1.7, align: 'c', wrap: true })
    background(surface, 'center-text', () => surface.text(m.layout, { x: cx - (holeR * 1.7) / 2, y: cy - m.h / 2 }))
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
}

interface Placed {
  m: PieLabel
  side: 'l' | 'r'
  /** ring-edge point the leader starts from */
  anchor: { x: number; y: number }
  /** x of the label edge nearest the centre (leader endpoint / text origin side) */
  edgeX: number
  idealY: number
  y: number
}

/** `ctr` / `inEnd` — centered on each slice's own midpoint at a fixed radius, no leader. */
export function drawInsideLabels(
  surface: Surface,
  slices: PieSlice[],
  measured: (MeasuredText | PieLabel | null)[],
  /** `radius`: label centres on that circle. `rim`: label boxes tucked just inside it. `ringOuter`: the rim a moved label's leader starts from. */
  o: { cx: number; cy: number; radius?: number; rim?: number; fontSize?: number; ringOuter?: number },
  /** Animation groups for bare-text labels: a slice's category (null = a combined slice, series 0). */
  cat?: (sliceIndex: number) => number | null,
): void {
  for (const sl of slices) {
    const m = measured[sl.index]
    if (!m) continue
    const dx = Math.sin(sl.midAngle)
    const dy = -Math.cos(sl.midAngle)
    // against the rim: the box's far side stops 4 pt short of the circle
    // (measured on PowerPoint 16.93 — a 12 pt "50%" ends 3.8 pt inside)
    // the vertical extent: one font size for a single line, plus the extra lines' height
    const lines = m.lines ?? 1
    const vext = o.fontSize != null ? o.fontSize + (m.h * (lines - 1)) / lines : m.h
    const radius = o.radius ?? o.rim! - 4 - (Math.abs(dx) * m.w) / 2 - (Math.abs(dy) * vext) / 2
    const x = o.cx + radius * dx
    const y = o.cy + radius * dy
    const box = { x: x - m.w / 2, y: y - m.h / 2, w: m.w, h: m.h }
    const R = o.ringOuter ?? o.rim ?? radius
    if ('draw' in m) m.draw(box, { x: o.cx + R * dx, y: o.cy + R * dy })
    else if (!cat) surface.text(m.layout, box)
    else {
      const c = cat(sl.index)
      const draw = () => surface.text(m.layout, box)
      if (c == null) scoped(surface, { role: 'series-extra', series: 0 }, draw)
      else animPoint(surface, 0, c, draw)
    }
  }
}

function drawOuterLabels(
  surface: Surface,
  slices: PieSlice[],
  measured: (PieLabel | null)[],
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
      it.m.draw({ x: textX, y: it.y, w: it.m.w, h: it.m.h }, it.anchor)
      // leader line only when the label was nudged off its ideal spot (and leaders are on)
      const leader = it.m.spec?.leader
      if (leader && !it.m.spec?.offset && Math.abs(cyLbl - it.idealY) > 3) {
        const elbowX = it.side === 'l' ? it.edgeX + 3 : it.edgeX - 3
        surface.polyline([it.anchor, { x: elbowX, y: cyLbl }, { x: it.edgeX, y: cyLbl }], leader)
      }
    }
  }
}

/**
 * Each pulled-out slice's explosion as PowerPoint draws it: the largest whole
 * percent, up to its own, at which the slice — apex and outer arc, moved out
 * along its bisector by explosion × its ring's outer radius — stays inside
 * `b` (PowerPoint 16.x: 100 / 200 / 400 % on one slice all stop at 15 %
 * against the chart's top edge; 20 % on every slice gives 9 / 10 / 15 %).
 */
function fitExplosions(
  rings: { values: (number | null)[] }[],
  holeSize: number,
  firstSliceAng: number,
  explodeByRing: number[][],
  cx: number,
  cy: number,
  R: number,
  b: Box,
): number[][] {
  const hole = holeSize > 0 ? holeSize / 100 : 0
  const band = (1 - hole) / Math.max(1, rings.length)
  const EPS = 1e-6
  return rings.map((ring, ri) => {
    const explode = explodeByRing[ri] ?? []
    if (!explode.some((e) => e > 0)) return explode
    const f = (hole + (ri + 1) * band) * R // the ring's outer radius
    const vals = ring.values.map((v) => (v == null || !Number.isFinite(v) ? 0 : v))
    const out = explode.slice()
    for (const sl of pieSlices({ values: vals, cx: 0, cy: 0, outerR: f, startAngle: firstSliceAng })) {
      const e = explode[sl.index] ?? 0
      if (!(e > 0)) continue
      // the arc's ends and every axis extreme (0, 90, 180, 270°) it passes
      const angles = [sl.startAngle, sl.endAngle]
      for (let k = Math.ceil(sl.startAngle / (Math.PI / 2)); k * (Math.PI / 2) <= sl.endAngle; k++) angles.push(k * (Math.PI / 2))
      const pts = [{ x: 0, y: 0 }, ...angles.map((a) => ({ x: f * Math.sin(a), y: -f * Math.cos(a) }))]
      const fits = (p: number) => {
        const ox = cx + p * f * Math.sin(sl.midAngle)
        const oy = cy - p * f * Math.cos(sl.midAngle)
        return pts.every(
          (q) => ox + q.x >= b.x - EPS && ox + q.x <= b.x + b.w + EPS && oy + q.y >= b.y - EPS && oy + q.y <= b.y + b.h + EPS,
        )
      }
      if (fits(e)) continue
      let pct = Math.floor(e * 100 + EPS)
      while (pct > 0 && !fits(pct / 100)) pct--
      out[sl.index] = pct / 100
    }
    return out
  })
}
