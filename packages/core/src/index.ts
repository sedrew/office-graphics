/**
 * core — the framework-agnostic math + geometry base for `charts` and `shapes`.
 *
 * Numbers / structural specs in, coordinates and `PathCmd[]` out. This package
 * imports nothing (no SVG serializer, no DOM, no fonts) so a pptx-building
 * engine can pull it in purely to *compute layout* — where axes, ticks, legend,
 * plot area and shape outlines land — without rendering anything.
 *
 * Layers:
 *   geometry/ — value→coordinate scales, band/bar subdivision, nice domains,
 *               tick lists, pie/arc + spline path math, radar polar geometry,
 *               box partitioning. (Pure; moved here verbatim from `charts`.)
 *   math/     — units (emu/pt/px, 60000ths°), vec2/mat2d, arc center↔endpoint,
 *               cubic Bézier + arc→cubic.
 *   path/     — the `PathCmd[]` contract, a fluent builder, ops (bbox, length,
 *               transform, flatten) and the `d` serializer.
 *   shape/    — DrawingML-style preset geometry: guide-formula evaluator,
 *               rounded-corner profiles (arc / superellipse / smooth / snip /
 *               scoop), annular sector, essential preset table.
 *   effect/   — shadow/glow/soft-edge/reflection model + math.
 *   color/    — DrawingML colour: the six colour elements, 28 transforms,
 *               theme + colour map + `phClr`, preset / system colour tables.
 */
export * as geometry from './geometry/index.js'
export * as math from './math/index.js'
export * as path from './path/index.js'
export * as shape from './shape/index.js'
export * as effect from './effect/index.js'
export * as color from './color/index.js'

// The shared structural contracts — re-exported flat so `charts` / `shapes` and
// downstream layout consumers can name them without reaching into a sub-layer.
export type { Pt, Box, PathCmd, TextMetrics, Insets } from './geometry/types.js'
export type { ColorSpec, ColorMod, ColorContext } from './color/index.js'
