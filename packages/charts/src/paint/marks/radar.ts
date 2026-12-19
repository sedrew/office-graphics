/**
 * paint/marks/radar.ts — radar series polygons.
 *
 *   standard → closed line
 *   marker   → closed line + point markers
 *   filled   → filled polygon, outlined only by the series' own `spPr.line`
 *              (PowerPoint draws a filled radar like an area: opaque, no line)
 *
 * A blank value drops that vertex (the polygon connects across).
 */
import type { Pt } from '@office-graphics/core/geometry/types.js'
import type { RadarGeometry } from '@office-graphics/core/geometry/radar.js'
import { linePath } from '@office-graphics/core/geometry/spline.js'
import type { Paint, Stroke, Surface } from '../../surface/types.js'
import { drawMarker, type MarkerStyle } from './line.js'
import { animating, point, runLengths, scoped } from '../anim.js'

/** A radar series line with no width of its own, pt. */
const LINE_WIDTH = 2.25

export interface RadarSeriesDraw {
  /** Animation groups: the series' index. */
  series?: number
  values: (number | null)[]
  color: string
  /** `spPr.fill` of a filled radar (with its alpha); `null` = no fill; absent = solid `color`. */
  fill?: Paint | null
  /** `spPr.line`; `null` = no line; absent = `color` at 2.25 pt (a filled radar: no line). */
  line?: Stroke | null
  /** The series' own marker (`marker` style); absent = a white-ringed dot. */
  marker?: MarkerStyle
}

export function drawRadar(
  surface: Surface,
  geo: RadarGeometry,
  series: RadarSeriesDraw[],
  style: 'standard' | 'marker' | 'filled',
): void {
  const anim = animating(surface)
  for (const s of series) {
    const pts: Pt[] = []
    const cats: number[] = []
    for (let i = 0; i < s.values.length; i++) {
      const v = s.values[i]
      if (v == null || !Number.isFinite(v)) continue
      pts.push(geo.point(i, v))
      cats.push(i)
    }
    if (pts.length < 2) continue
    const grouped = anim && s.series != null

    const own: Stroke | undefined = s.line ? { join: 'round', ...s.line } : undefined
    if (style === 'filled') {
      const fill = s.fill === null ? undefined : (s.fill ?? { kind: 'solid' as const, color: s.color })
      if (fill || own) {
        if (grouped) scoped(surface, { role: 'series-area', series: s.series }, () => surface.polygon(pts, { fill, stroke: own }))
        else surface.polygon(pts, { fill, stroke: own })
      }
    } else if (s.line !== null) {
      const stroke: Stroke = own ?? { paint: { kind: 'solid', color: s.color }, width: LINE_WIDTH, join: 'round' }
      const cmds = linePath([...pts, pts[0]])
      if (grouped) scoped(surface, { role: 'series-line', series: s.series, hints: runLengths(cmds, cats) }, () => surface.path(cmds, { stroke }))
      else surface.path(cmds, { stroke })
    }
    if (style === 'marker') {
      pts.forEach((p, k) => {
        const draw = () => {
          if (s.marker) drawMarker(surface, p, s.marker)
          else
            surface.circle(p, 2.75, {
              fill: { kind: 'solid', color: s.color },
              stroke: { paint: { kind: 'solid', color: '#FFFFFF' }, width: 1 },
            })
        }
        if (grouped) point(surface, s.series!, cats[k], draw)
        else draw()
      })
    }
  }
}
