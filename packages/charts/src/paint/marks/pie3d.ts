/**
 * paint/marks/pie3d.ts — 3-D pie (`c:pie3DChart`) marks + slice labels.
 *
 * Geometry is `core`'s `pie3DGeometry` (orthographic; faces in painter's
 * order). Shading, measured on PowerPoint 16.93: a slice's top keeps its
 * colour (× 0.985); the side is lit from the left — brightness
 * k = 0.6 − 0.23·sin θ of the face's outward direction θ (0 = away from the
 * viewer, clockwise): ≈ 0.39 at 3 o'clock, 0.55 in front, 0.84 at 9 o'clock.
 * A wall shades across its span; a radial cut face is flat.
 */
import type { Box } from '@office-graphics/core/geometry/types.js'
import { pie3DGeometry } from '@office-graphics/core/geometry/pie3d.js'
import { makeFormatter } from '../../format.js'
import type { MeasureText } from '../../measure/text.js'
import type { Paint, Surface, TextRunLike } from '../../surface/types.js'
import { paintColor } from '../../surface/types.js'
import type { ChartModel } from '../../resolve.js'
import { DEFAULTS } from '../../spec.js'
import { shift } from '../../theme.js'
import { hex } from '../../theme.js'
import { point } from '../anim.js'

const TOP = 0.985
const lit = (theta: number) => Math.max(0, Math.min(1, 0.6 - 0.23 * Math.sin(theta)))

export function drawPie3D(model: ChartModel, surface: Surface, plot: Box, measure: MeasureText): void {
  const pie = model.pie
  const ring = model.series[0]
  if (!pie?.threeD || !ring) return
  const vals = ring.values.map((v) => (v == null || !Number.isFinite(v) ? 0 : v))
  const g = pie3DGeometry({
    values: vals,
    box: plot,
    rotX: pie.threeD.rotX,
    startAngle: pie.firstSliceAng,
    explode: pie.explodeByRing[0],
  })
  if (!g) return

  // a slice's base colour (`dPt` / varyColors / series)
  const base = (i: number): string | null => {
    const point = ring.pointFills?.[i]
    if (point === null) return null
    const p: Paint | undefined = point ?? (pie.varyColors ? { kind: 'solid', color: pie.sliceColors[i] ?? '#4472C4' } : ring.fill)
    return paintColor(p)
  }
  const tone = (c: string, k: number) => shift(c, -(1 - k))
  for (const f of g.faces) {
    const c = base(f.index)
    if (c === null) continue
    const fill: Paint =
      f.kind === 'top'
        ? { kind: 'solid', color: tone(c, TOP) }
        : f.kind === 'side'
          ? { kind: 'solid', color: tone(c, lit(f.from)) }
          : // a front wall runs right (its `from`, near 3 o'clock) → left: left stop = `to`
            { kind: 'linear', angle: 0, stops: [{ offset: 0, color: tone(c, lit(f.to)) }, { offset: 1, color: tone(c, lit(f.from)) }] }
    point(surface, 0, f.index, () => surface.path(f.path, { fill }))
  }

  // labels on the slice tops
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
  const total = vals.reduce((a, b) => a + (b > 0 ? b : 0), 0) || 1
  for (const s of g.slices) {
    if (ring.pointFills?.[s.index] === null) continue
    const v = vals[s.index]
    const parts: string[] = []
    if (dl.showCatName) parts.push(String(model.categories[s.index] ?? ''))
    if (dl.showSerName) parts.push(ring.name)
    if (dl.showVal) parts.push(fmt(v))
    if (dl.showPercent) parts.push(Math.round((v / total) * 100) + '%')
    const m = measure([{ text: parts.join(dl.separator ?? ' '), ...font }])
    // on the top, 2/3 of the way out along the slice's middle
    const x = g.cx + s.dx + (g.rx * 2 * Math.sin(s.midAngle)) / 3
    const y = g.cy + s.dy - (g.ry * 2 * Math.cos(s.midAngle)) / 3
    point(surface, 0, s.index, () => surface.text(m.layout, { x: x - m.w / 2, y: y - m.h / 2 }))
  }
}
