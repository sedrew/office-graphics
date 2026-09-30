/**
 * effect/ — shape-effect model + math (shadow / glow / soft edge / reflection).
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
  ResolvedShadow,
  ResolvedGlow,
  ResolvedSoftEdge,
  ResolvedReflection,
} from './types.js'
export {
  resolveEffects,
  resolveShadow,
  resolveGlow,
  resolveSoftEdge,
  resolveReflection,
  blurToStdDev,
  type ResolvedEffects,
} from './resolve.js'
