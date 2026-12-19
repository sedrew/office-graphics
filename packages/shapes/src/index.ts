/**
 * shapes — MS Office auto-shape geometry rendered to SVG / path data.
 *
 * Where `charts` turns a `ChartSpec` into a self-contained SVG chart, `shapes`
 * does the same for preset shape geometry: a `ShapeSpec` (preset name +
 * PowerPoint-style adjust fractions + fill / stroke / effects) → resolved
 * geometry from `core/shape` → the shared `PathCmd[]` contract → SVG.
 *
 *   import { roundedRect, renderShapeSVG } from '@office-graphics/shapes'
 *   const { svg } = renderShapeSVG(roundedRect({ w: 200, h: 120, cornerStyle: 'squircle' }))
 *
 * Bring your own surface with `toPath` / `resolveGeometry` — they never touch
 * SVG, so a pptx-assembly or canvas consumer can use them for layout only.
 */
export type {
  ShapeSpec,
  PresetName,
  CornerStyle,
  Fill,
  SolidFill,
  LinearGradientFill,
  PathGradientFill,
  PatternFill,
  PictureFill,
  GroupFill,
  BlipEffect,
  FillToRect,
  Stroke,
  Effect,
  CustomGeometry,
  CustomPath,
} from './spec.js'

export {
  resolveGeometry,
  toPath,
  textRectOf,
  type ShapeGeometry,
} from './geometry.js'

export { renderShapeSVG, DEFAULT_FILL, type RenderOpts, type RenderResult, type ShapeAnimHints } from './render.js'
export {
  toDrawingML,
  type DrawingMLShape,
  type DrawingMLGeometry,
  type DrawingMLFill,
  type DrawingMLLine,
  type DrawingMLShadow,
  type DrawingMLGlow,
  type DrawingMLReflection,
  type DrawingMLPresetShadow,
  type DrawingMLFillOverlay,
  type DrawingMLEffect,
  type DrawingMLEffectDag,
} from './drawingml.js'
export { buildFilter, type FilterResult } from './effect-svg.js'
export { buildVectorEffects, type VectorEffectsInput, type VectorEffectsResult } from './effect-vector.js'
export { blurredEdgeSteps, probit, BLUR_STEPS, type EdgeSteps } from '@office-graphics/core/effect/steps.js'
export { blipFilter, colorAt } from './fill-svg.js'

export {
  rect,
  roundedRect,
  squircle,
  ellipse,
  triangle,
  chevron,
  arrow,
  donut,
  pie,
  star,
  polygon,
} from './api.js'

// Re-export the low-level preset table so callers can reach presets the
// friendly builders don't cover yet, plus the shared `PathCmd[] → d`
// serialiser (`toD`).
export {
  resolvePreset,
  presetAdjToOoxml,
  presetAdjFromOoxml,
  presetGuideSlots,
  HAND_BUILT_GUIDES,
  PRESET_NAMES,
  presetAngleSlots,
  adjFromDrawingMLAngles,
  adjToDrawingMLAngles,
  type AdjAngleOrigin,
  type AdjGuideKind,
  type PresetGuideSlot,
  presetHandles,
  type PresetHandle,
  type PresetHandleAxis,
  type PresetHandleOpts,
} from '@office-graphics/core/shape/index.js'
export { fromD } from '@office-graphics/core/path/index.js'
export { toD } from '@office-graphics/core/path/to-d.js'
// Shape IR → render targets (independent — importing one doesn't pull the other)
export { shapeToD, shapeToSvgPath } from './render/svg.js'
export { shapeToCss, pathToCss, type CssShape } from './render/css.js'
