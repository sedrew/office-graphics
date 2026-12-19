/**
 * debug.ts — the flat geometry dump `renderChartSVG(spec, { debug: true })`
 * returns alongside the (annotated) SVG.
 *
 * Everything here is filled in by `paintChart` only when a dump object is
 * passed — zero cost otherwise. An agent reads this next to the per-element
 * diff report to see *why* a component is off ("plot x = 68 / detected 56").
 */
import type { Box } from '@office-graphics/core/geometry/types.js'

export interface LayoutDump {
  chart: { w: number; h: number }
  plotArea?: (Box & { source: 'auto' | 'manualLayout' }) | null
  valueAxis?: {
    domain: [number, number]
    step: number
    ticks: number[]
    /** cross-axis coordinate (px) of each major tick */
    coords: number[]
  } | null
  categoryAxis?: { count: number; step: number; anchors: number[] } | null
  legend?: (Box & { entries: number }) | null
  title?: Box | null
  bars?: {
    series: number
    category: number
    value: number
    rect: [number, number, number, number]
  }[]
  /** Data-label boxes actually drawn (bar/column only, so far). */
  labels?: {
    series: number
    category: number
    text: string
    rect: [number, number, number, number]
  }[]
}
