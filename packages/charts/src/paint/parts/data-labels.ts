/**
 * paint/parts/data-labels.ts — value labels for bar/column marks and for
 * line points.
 *
 * Bars: `outEnd` (default for clustered) sits just past the bar end; `ctr`
 * (default for stacked) is centered in the segment; `inEnd` hugs the inside of
 * the bar end — a label longer than its bar starts at the base instead and
 * runs out past the end (PowerPoint). Labels outside the plot box are
 * dropped. Points: `t` / `b` / `l` / `r` (default) beside the marker, `ctr`
 * on it. A label turned by `rotation` is placed by its rotated box.
 *
 * Then, per label (measured on PowerPoint 16.93, `tests/three-d` sets
 * `labels2` / `labels3h`): `offset` moves it off its spot (`manualLayout`);
 * a `leader` is drawn from its point to the nearest side of the moved box,
 * ending in a short horizontal elbow; `size` fixes the box (`c15:layout`, text
 * wrapped and centred inside); `look.shape` draws the frame as that preset —
 * an ellipse around the text box (× √2), a callout with its tail at `tip`.
 */
import type { Box, PathCmd, Pt } from '@office-graphics/core/geometry/types.js'
import type { BarRect } from '@office-graphics/core/geometry/band.js'
import type { MeasureText, MeasuredText } from '../../measure/text.js'
import { resolvePreset, type PresetName } from '@office-graphics/core/shape/index.js'
import type { Stroke, Surface, TextLayout, TextRunLike } from '../../surface/types.js'
import { point } from '../anim.js'
import type { LabelShape } from '../../spec.js'
import { rotatedExtent, rotatedOrigin } from './rotated.js'
import { LABEL_INSET, LABEL_KEY, labelPad, type LabelLook } from './label-content.js'

/**
 * One point's label, when the caller decides per point (`c:dLbl` overrides,
 * names, frames): its text runs, position, look and rotation. Wrapped to
 * `maxWidth` when given.
 */
export interface LabelSpec<P extends string = string> {
  runs: TextRunLike[]
  position: P
  look?: LabelLook | null
  rotation?: number
  maxWidth?: number
  /** Moved off its spot, pt (`manualLayout` x / y × the chart size). */
  offset?: { dx: number; dy: number }
  /** A fixed box, pt (`c15:layout` w / h × the chart size). */
  size?: { w: number; h: number }
  /** The leader line's stroke, drawn when the label is moved off its point. */
  leader?: Stroke
}

/** A callout's tail tip on a column: its centre, this far in from the end (PowerPoint, `labels3h`). */
export const CALLOUT_TIP_INSET = 14.3
/** The leader's last, horizontal segment, pt. */
const LEADER_ELBOW = 3.5

export type LabelPos = 'ctr' | 'inEnd' | 'inBase' | 'outEnd' | 'bestFit'

export interface BarLabelsInput {
  plot: Box
  rects: BarRect[]
  format: (v: number) => string
  position: LabelPos
  barDir: 'col' | 'bar'
  font: Omit<TextRunLike, 'text'>
  measure: MeasureText
  /** Degrees, clockwise (`txPr.rotation`). */
  rotation?: number
  /** Per-bar label (overrides `format` / `position` / `font` / `rotation`); null = none. */
  label?: (r: BarRect) => LabelSpec<LabelPos> | null
  /**
   * The chart box: a label past the plot is kept and pushed inside this box
   * (PowerPoint draws an `outEnd` label over the plot's edge). Absent = labels
   * outside the plot are dropped.
   */
  bounds?: Box
  /**
   * Clustered bars: a `ctr` label that does not fit its bar starts at the base,
   * as `inEnd` does (PowerPoint 16.x). Stacked segments keep it centred.
   */
  clustered?: boolean
}

/** A drawn label's own box — same coordinate space as `BarRect`. */
export interface BarLabelBox {
  series: number
  category: number
  text: string
  x: number
  y: number
  w: number
  h: number
}

const GAP = 2
/**
 * `inEnd` / `inBase` (and a `ctr` that does not fit): PowerPoint 16.x puts the
 * label's box — the text plus the default insets (3 pt across, 1.5 pt along;
 * an unframed label has them too) — 3 pt inside the bar's end / base.
 */
const IN_GAP = 3
/** Point label ↔ marker edge, pt (PowerPoint 16.93, `labels` probes). */
const POINT_GAP = 5

/** Returns each drawn label's own box (position + size), keyed by series/category. */
export function drawBarLabels(surface: Surface, inp: BarLabelsInput): BarLabelBox[] {
  const { plot } = inp
  const horizontal = inp.barDir === 'bar'
  const boxes: BarLabelBox[] = []

  for (const r of inp.rects) {
    if (!Number.isFinite(r.value) || r.value === 0) continue
    const spec: LabelSpec<LabelPos> | null = inp.label
      ? inp.label(r)
      : { runs: [{ text: inp.format(r.value), ...inp.font }], position: inp.position, rotation: inp.rotation }
    if (!spec || !spec.runs.length || !spec.runs.some((x) => x.text)) continue
    const text = spec.runs.map((x) => x.text).join('')
    const { t, m, pad } = measureLabel(inp.measure, spec)
    const position = spec.position
    // an unframed label measures as bare text: add the box's default insets
    const unframed = pad.every((v) => v === 0)
    const ix = unframed ? LABEL_INSET.x : 0
    const iy = unframed ? LABEL_INSET.y : 0
    // inside the bar: the box IN_GAP from the end / base
    const ia = (horizontal ? ix : iy) + IN_GAP // along the bar
    const extent = horizontal ? m.w : m.h
    const length = horizontal ? r.w : r.h
    // longer than the bar: PowerPoint starts it at the base (inside it) and lets
    // it run out past the end, never past the base onto the axis
    const fits = extent + 2 * ia <= length + 1e-6
    const pos = (position === 'inEnd' || (position === 'ctr' && inp.clustered)) && !fits ? 'inBase' : position

    let x: number
    let y: number
    if (!horizontal) {
      x = r.x + r.w / 2 - m.w / 2
      const top = r.y // bar end (positive bars grow upward, so `y` is the end)
      const bottom = r.y + r.h
      switch (pos) {
        case 'ctr':
          y = (top + bottom) / 2 - m.h / 2
          break
        case 'inEnd':
          y = r.negative ? bottom - m.h - ia : top + ia
          break
        case 'inBase':
          y = r.negative ? top + ia : bottom - m.h - ia
          break
        default: // outEnd / bestFit
          y = r.negative ? bottom + GAP : top - m.h - GAP
      }
    } else {
      y = r.y + r.h / 2 - m.h / 2
      const end = r.negative ? r.x : r.x + r.w
      const base = r.negative ? r.x + r.w : r.x
      switch (pos) {
        case 'ctr':
          x = r.x + r.w / 2 - m.w / 2
          break
        case 'inEnd':
          x = r.negative ? end + ia : end - m.w - ia
          break
        case 'inBase':
          x = r.negative ? base - m.w - ia : base + ia
          break
        default:
          x = r.negative ? end - m.w - GAP : end + GAP
      }
    }

    if (spec.offset) {
      x += spec.offset.dx
      y += spec.offset.dy
    }
    if (inp.bounds) {
      const b = inp.bounds
      x = Math.max(b.x, Math.min(b.x + b.w - m.w, x))
      y = Math.max(b.y, Math.min(b.y + b.h - m.h, y))
    } else {
      if (y < plot.y - 0.5 || y + m.h > plot.y + plot.h + 0.5) continue
      if (x < plot.x - 0.5 || x + m.w > plot.x + plot.w + 0.5) continue
    }
    // the bar's end: the leader starts there, a callout points a little inside
    const len = horizontal ? r.w : r.h
    const sign = r.negative ? -1 : 1
    const inset = Math.min(CALLOUT_TIP_INSET, len / 2)
    const anchor = horizontal
      ? { x: r.negative ? r.x : r.x + r.w, y: r.y + r.h / 2 }
      : { x: r.x + r.w / 2, y: r.negative ? r.y + r.h : r.y }
    const tip = horizontal ? { x: anchor.x - sign * inset, y: anchor.y } : { x: anchor.x, y: anchor.y + sign * inset }
    const box = { x, y, w: m.w, h: m.h }
    point(surface, r.series, r.category, () => {
      drawLabel(surface, t, box, spec, pad, tip)
      if (spec.offset) drawLeader(surface, anchor, box, spec.leader)
    })
    boxes.push({ series: r.series, category: r.category, text, x, y, w: m.w, h: m.h })
  }

  return boxes
}

const ROUND = new Set(['ellipse', 'wedgeEllipseCallout'])

/** The label's unrotated outer box: text + insets (+ key), an ellipse around that, or the fixed `size`. */
function outerSize(t: MeasuredText, pad: [number, number, number, number], spec: LabelSpec): { w: number; h: number } {
  if (spec.size) return spec.size
  const w = t.w + pad[0] + pad[2]
  const h = t.h + pad[1] + pad[3]
  return spec.look?.shape && ROUND.has(spec.look.shape) ? { w: w * Math.SQRT2, h: h * Math.SQRT2 } : { w, h }
}

/** Measure a label: its text, its outer box (rotated) and the padding. */
export function measureLabel(measure: MeasureText, spec: LabelSpec) {
  const pad = labelPad(spec.look ?? null)
  let t = measure(spec.runs)
  const wrapAt = spec.size ? Math.max(1, spec.size.w - pad[0] - pad[2]) : spec.maxWidth
  if (t.lines > 1 && !(wrapAt && t.w > wrapAt)) {
    // separate lines (a `\n` separator): centred on each other
    t = measure(spec.runs, { maxWidth: t.w + 0.01, align: 'c' })
  } else if (wrapAt && t.w > wrapAt) {
    // wrap at the width, the lines centred in a box as wide as the longest
    const wrapped = measure(spec.runs, { maxWidth: wrapAt })
    t = measure(spec.runs, { maxWidth: wrapped.w + 0.01, align: 'c' })
  }
  const o = outerSize(t, pad, spec)
  return { t, pad, m: rotatedExtent(o.w, o.h, spec.rotation ?? 0), lines: t.lines }
}

/** A label frame's outline in its box: the preset (a callout's tail at `tip`), or none for a plain rectangle. */
function framePath(shape: LabelShape | undefined, box: Box, tip?: Pt): PathCmd[] | null {
  if (!shape || shape === 'rect') return null
  const adj = shape.startsWith('wedge') && tip ? [(tip.x - box.x - box.w / 2) / box.w, (tip.y - box.y - box.h / 2) / box.h] : undefined
  const r = resolvePreset(shape as PresetName, { w: box.w, h: box.h, adj })
  return r.path.map((c): PathCmd => {
    switch (c[0]) {
      case 'M':
      case 'L':
        return [c[0], c[1] + box.x, c[2] + box.y]
      case 'C':
        return ['C', c[1] + box.x, c[2] + box.y, c[3] + box.x, c[4] + box.y, c[5] + box.x, c[6] + box.y]
      case 'A':
        return ['A', c[1], c[2], c[3], c[4], c[5], c[6] + box.x, c[7] + box.y]
      default:
        return c
    }
  })
}

/** Draw a label filling the box `b`: frame (rect or preset), key, then the text centred inside. */
export function drawLabel(surface: Surface, t: MeasuredText, b: Box, spec: LabelSpec, pad: [number, number, number, number], tip?: Pt): void {
  const look = spec.look
  const rot = spec.rotation ?? 0
  if (!look?.frame && !look?.key && !spec.size && !(look?.shape && ROUND.has(look.shape))) {
    stamp(surface, t, b, rot)
    return
  }
  // unrotated box, centred on `b`
  const o = outerSize(t, pad, spec)
  const box = { x: b.x + b.w / 2 - o.w / 2, y: b.y + b.h / 2 - o.h / 2, w: o.w, h: o.h }
  // the text block (text + insets + key) centred in the box
  const iw = t.w + pad[0] + pad[2]
  const ih = t.h + pad[1] + pad[3]
  const inner = { x: box.x + (o.w - iw) / 2, y: box.y + (o.h - ih) / 2 }
  const body = (): void => {
    if (look?.frame) {
      const path = framePath(look.shape, box, tip)
      if (path) surface.path(path, { fill: look.frame.fill, stroke: look.frame.stroke })
      else surface.rect(box, { fill: look.frame.fill, stroke: look.frame.stroke })
    }
    if (look?.key) {
      const k = LABEL_KEY
      const kx = inner.x + (look.frame ? pad[2] : 0)
      surface.rect({ x: kx, y: inner.y + pad[1] + t.h / 2 - k / 2 - 1.25, w: k, h: k }, { fill: { kind: 'solid', color: look.key } })
    }
    surface.text(t.layout, { x: inner.x + pad[0], y: inner.y + pad[1] })
  }
  if (!rot) body()
  else surface.group({ rotate: rot, pivot: { x: b.x + b.w / 2, y: b.y + b.h / 2 } }, body)
}

/**
 * A leader from `anchor` (the point) to a moved label's box: to the middle of
 * the side facing the point, ending in a short horizontal elbow; to the top /
 * bottom middle when the point is straight above / below. None when the
 * point is inside the box (or no stroke).
 */
export function drawLeader(surface: Surface, anchor: Pt, box: Box, stroke?: Stroke): void {
  if (!stroke) return
  const inX = anchor.x >= box.x && anchor.x <= box.x + box.w
  const inY = anchor.y >= box.y && anchor.y <= box.y + box.h
  if (inX && inY) return
  const cy = box.y + box.h / 2
  if (!inX) {
    const left = anchor.x < box.x
    const ex = left ? box.x : box.x + box.w
    const elbow = left ? ex - LEADER_ELBOW : ex + LEADER_ELBOW
    surface.polyline([anchor, { x: elbow, y: cy }, { x: ex, y: cy }], stroke)
    return
  }
  const ey = anchor.y < box.y ? box.y : box.y + box.h
  surface.polyline([anchor, { x: box.x + box.w / 2, y: ey }], stroke)
}

/** Draw a measured block so that, turned by `rot`, it fills the box `b`. */
function stamp(surface: Surface, t: { w: number; h: number; layout: TextLayout }, b: Box, rot: number): void {
  if (!rot) {
    surface.text(t.layout, { x: b.x, y: b.y })
    return
  }
  const at = rotatedOrigin({ x: t.w / 2, y: t.h / 2 }, { x: b.x + b.w / 2, y: b.y + b.h / 2 }, rot)
  surface.text(t.layout, at, { rotate: rot })
}

export type PointLabelPos = 'ctr' | 't' | 'b' | 'l' | 'r'

export interface PointLabelsInput {
  points: { series: number; category: number; value: number; x: number; y: number }[]
  format: (v: number) => string
  position: PointLabelPos
  font: Omit<TextRunLike, 'text'>
  measure: MeasureText
  /** Distance from the point to the marker's edge (half its size; 0 without a marker). */
  offset: number
  /** Degrees, clockwise (`txPr.rotation`). */
  rotation?: number
  /** Per-point label (overrides `format` / `position` / `font` / `rotation`); null = none. */
  label?: (p: PointLabelsInput['points'][number]) => LabelSpec<PointLabelPos> | null
  /**
   * Radar: labels sit outward along the ray from this centre, the box's near
   * side the usual distance past the marker (`t` / `r` / `b` / `l` on the axes).
   */
  radialFrom?: Pt
}

/** Value labels beside line points; returns each drawn label's own box. */
export function drawPointLabels(surface: Surface, inp: PointLabelsInput): BarLabelBox[] {
  const boxes: BarLabelBox[] = []
  // measured: 5 pt past the marker's edge — a point with no marker keeps the
  // room of an automatic (7 pt) one
  const d = Math.max(inp.offset, 3.5) + POINT_GAP
  for (const p of inp.points) {
    if (!Number.isFinite(p.value)) continue
    const spec: LabelSpec<PointLabelPos> | null = inp.label
      ? inp.label(p)
      : { runs: [{ text: inp.format(p.value), ...inp.font }], position: inp.position, rotation: inp.rotation }
    if (!spec || !spec.runs.some((x) => x.text)) continue
    const text = spec.runs.map((x) => x.text).join('')
    const { t, m, pad } = measureLabel(inp.measure, spec)
    let x = p.x - m.w / 2
    let y = p.y - m.h / 2
    const ray = inp.radialFrom && Math.hypot(p.x - inp.radialFrom.x, p.y - inp.radialFrom.y) > 1e-6
      ? { x: p.x - inp.radialFrom.x, y: p.y - inp.radialFrom.y }
      : null
    if (ray) {
      const n = Math.hypot(ray.x, ray.y)
      const ux = ray.x / n
      const uy = ray.y / n
      x = p.x + ux * d + (ux * m.w) / 2 - m.w / 2
      y = p.y + uy * d + (uy * m.h) / 2 - m.h / 2
    } else switch (spec.position) {
      case 't':
        y = p.y - d - m.h
        break
      case 'b':
        y = p.y + d
        break
      case 'l':
        x = p.x - d - m.w
        break
      case 'r':
        x = p.x + d
        break
    }
    if (spec.offset) {
      x += spec.offset.dx
      y += spec.offset.dy
    }
    const box = { x, y, w: m.w, h: m.h }
    point(surface, p.series, p.category, () => {
      drawLabel(surface, t, box, spec, pad, p)
      if (spec.offset) drawLeader(surface, p, box, spec.leader)
    })
    boxes.push({ series: p.series, category: p.category, text, x, y, w: m.w, h: m.h })
  }
  return boxes
}
