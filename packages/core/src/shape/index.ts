/**
 * shape/ — DrawingML-style preset geometry.
 *
 * Two layers coexist (see DECISIONS 014):
 *
 *   ir + library + render/{path,polygon}   — the declarative Shape IR.
 *     `shape(name, opts)` and `resolvePreset(name).ir` return structured data
 *     (`rect` / `ellipse` / `polygon` / `arc` / `path` / `group`). `core` keeps
 *     only the lowering (`shapeToPath`) and flattening (`shapeToPolygon`); the
 *     SVG / CSS encoders live in the `shapes` package (`shapes/render/*`).
 *
 *   presets + resolvePreset   — the builder table (→ `{ ir, path, textRect }`).
 *     The parity corpus runs against this; builders emit real IR kinds where
 *     they can, else a `path` node.
 *
 * `guides`   — the `a:gd/@fmla` mini-language evaluator (for custom geometry).
 * `corner`   — `emitRoundedRectPath` with five corner profiles.
 * `annular`  — ring / ring-slice sectors (donut, pie, blockArc).
 */
export type {
  Shape,
  RectShape,
  EllipseShape,
  PolygonShape,
  ArcShape,
  PathShape,
  GroupShape,
  Corner,
  Vec2,
} from './ir.js'
export { rect, ellipse, polygon } from './ir.js'
export { shape, SHAPE_NAMES, type ShapeName, type ShapeOpts } from './library.js'
export { shapeToPath } from './render/path.js'
export { shapeToPolygon, shapeToRings } from './render/polygon.js'
export {
  emitRoundedRectPath,
  uniformCorners,
  radiusClampFactor,
  type CornerProfile,
  type CornerSpec,
  type Corners4,
} from './corner.js'
export { annularSector, polar } from './annular.js'
export type { AnnularSectorInput } from './annular.js'
export {
  resolvePreset,
  presetAdjToOoxml,
  presetAdjFromOoxml,
  presetGuideSlots,
  HAND_BUILT_GUIDES,
  presetAngleSlots,
  adjFromDrawingMLAngles,
  adjToDrawingMLAngles,
  presetVisualBox,
  paintPaths,
  PRESET_NAMES,
  type PresetName,
  type PresetInput,
  type ResolvedShape,
  type AdjAngleOrigin,
  type AdjGuideKind,
  type PresetGuideSlot,
} from './presets.js'
export {
  evalGuides,
  evalFormula,
  baseEnv,
  type Guide,
  type GuideEnv,
} from './guides.js'
export {
  presetHandles,
  type PresetHandle,
  type PresetHandleAxis,
  type PresetHandleOpts,
} from './handles.js'
export {
  evalPresetDef,
  presetDefDefaults,
  type PresetDef,
  type DefPath,
  type DefPathCmd,
  type DefPathFill,
  type DefHandle,
  type EvaluatedPreset,
  type EvaluatedPath,
  type EvaluatedHandle,
  type PresetHandleSource,
} from './preset-def.js'
export {
  PRESET_DASHES,
  COMPOUND_BANDS,
  isPresetDash,
  dashLengths,
  svgDashArray,
  lineEndGeometry,
  pathEnds,
  trimPathEnds,
  offsetPolyline,
  signedArea,
  compoundStrokes,
  type PresetDash,
  type Compound,
  type LineEnd,
  type LineEndType,
  type LineEndSize,
  type LineEndGeometry,
} from './line.js'
export { MIN_SVG_DASH, positiveDashArray, svgDashLengths, type LineCap } from './dash.js'
export { PRESET_PATTERNS, PATTERN_PIXEL, type PresetPatternName } from './patterns.js'
export {
  PATH_OVERSHOOT,
  PATH_GAMMA,
  pathFocus,
  circleGradient,
  rectGradient,
  shapeGradientSteps,
  linearGradientLine,
  tileLayout,
  naturalSize,
  grayWeights,
  lumTransfer,
  hslSwapped,
  tintHue,
  tintPixel,
  hslPixel,
  fitColorMatrix,
  type FillToRect,
  type TileAlign,
} from './fill.js'
