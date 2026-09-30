/**
 * geometry/ — the pure math + positioning layer.
 *
 * No imports from `surface/`, `measure/` or any renderer. Numbers in,
 * coordinates out. Independently unit-testable without SVG snapshots.
 */
export type { Pt, Box, PathCmd, TextMetrics, Insets } from './types.js'
export { linearScale, logScale, bandScale } from './scale.js'
export type { LinearScale, LogScale, BandScale } from './scale.js'
export { niceNum, niceDomain } from './nice.js'
export type { NiceDomain } from './nice.js'
export { valueExtent, flatExtent } from './domain.js'
export type { Grouping } from './domain.js'
export { tickValues, minorTickValues, cleanFloat } from './ticks.js'
export { crisp } from './snap.js'
export { computeBars } from './band.js'
export type { BarRect, BarGrouping, ComputeBarsInput } from './band.js'
export { pieSlices, polar } from './arc.js'
export type { PieSlice, PieInput } from './arc.js'
export { linePath, smoothPath, areaPath } from './spline.js'
export { radarGeometry, radarAngles } from './radar.js'
export type { RadarGeometry } from './radar.js'
export { partition } from './partition.js'
export type { PartitionInput, PartitionResult } from './partition.js'
