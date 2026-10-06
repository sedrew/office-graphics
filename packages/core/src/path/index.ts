/**
 * path/ — the `PathCmd[]` contract, a fluent builder, ops, and the `d`
 * serializer. Everything a Surface consumes flows through here.
 *
 * Geometry hygiene (SVG path pitfalls we design against — W3C SVG "Paths",
 * §9; Pomax "A Primer on Bézier Curves"; Raph Levien / kurbo):
 *   - y is DOWN; (0,0) is the top-left. Every angle/normal in `core` follows.
 *   - closed regions always end in `Z` (`ensureClosed` enforces it) — an
 *     implied close edge flips winding and breaks fill.
 *   - only absolute commands (`M L C A Z`) are emitted — never mixed rel/abs.
 *   - curves are cubic `C` (S-curves need it) or `A`; `Q` is never emitted.
 *   - opposite winding on the outer/inner contour makes a hole under the
 *     default `nonzero` rule (see `shape/annular`); pass `fill-rule="evenodd"`
 *     at the Surface for self-intersecting geometry.
 *   - coordinates are rounded at serialise time (`toD`) and, when a path is
 *     hashed/re-transformed, by `roundPath`.
 * Not attempted here: true parallel-curve (stroke) offset of cubic Béziers —
 * it has no exact form; Tiller–Hanson / Levien approximations are a TODO.
 */
export type { PathCmd, Pt, Box } from './types.js'
export { PathBuilder, path } from './builder.js'
export { toD, num } from './to-d.js'
export { fromD } from './from-d.js'
export {
  transformPath,
  flattenPath,
  pathBBox,
  pathLength,
  roundPath,
  ensureClosed,
  pointAtLength,
  simplifyPolyline,
  simplifyPath,
  arcsToCubics,
} from './ops.js'
