/**
 * effect/ — shape-effect model + math (`a:effectLst` / `a:effectDag`: shadows,
 * preset shadows, glow, soft edge, blur, reflection, fill overlay).
 *
 * `core` computes the numbers; the renderer builds the `<filter>`. Effects
 * never touch `PathCmd[]`.
 */
export type {
  Effect,
  OuterShadow,
  InnerShadow,
  Glow,
  SoftEdge,
  Reflection,
  Blur,
  PresetShadow,
  FillOverlay,
  OverlayFill,
  EffectDag,
  RectAlign,
  Affine,
  ResolvedShadow,
  ResolvedGlow,
  ResolvedSoftEdge,
  ResolvedReflection,
  ResolvedBlur,
  ResolvedFillOverlay,
} from './types.js'
export {
  resolveEffects,
  resolveShadow,
  resolvePresetShadow,
  resolveGlow,
  resolveSoftEdge,
  resolveBlur,
  resolveReflection,
  resolveFillOverlay,
  resolveDag,
  blurToStdDev,
  PRESET_SHADOWS,
  alignPoint,
  effectAffine,
  applyAffine,
  mul as mulAffine,
  type ResolvedEffects,
  type ResolvedDag,
} from './resolve.js'
