/**
 * math/ — units, vectors, affine transforms, arc + Bézier primitives.
 *
 * The numeric bedrock under `path/` and `shape/`. Pure; no `PathCmd`
 * construction lives here beyond the single-command arc converters.
 */
export * from './units.js'
export * as vec from './vec.js'
export type { Vec2 } from './vec.js'
export * as mat from './mat.js'
export type { Mat2D } from './mat.js'
export {
  centerToEndpoint,
  endpointToCenter,
  ellipsePoint,
  drawmlArcTo,
  type CenterArc,
  type EndpointArc,
} from './arc.js'
export {
  cubicAt,
  cubicSplit,
  cubicBBox,
  flattenCubic,
  arcArm,
  arcToCubics,
  type Cubic,
} from './bezier.js'
