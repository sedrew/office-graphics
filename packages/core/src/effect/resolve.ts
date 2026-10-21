/**
 * effect/resolve.ts — effect model → renderer-ready numbers. Pure.
 *
 * The one non-obvious mapping: SVG's `feGaussianBlur` is parametrised by the
 * Gaussian *standard deviation*, and a visually-matching blur has
 * `stdDev ≈ blurRad / 2` (a Gaussian's visible extent is ~2σ each side).
 * Direction/distance decompose the usual way: `dx = dist·cos θ`,
 * `dy = dist·sin θ`.
 */
import { degToRad } from '../math/units.js'
import type {
  Effect,
  Glow,
  InnerShadow,
  OuterShadow,
  Reflection,
  SoftEdge,
  ResolvedGlow,
  ResolvedReflection,
  ResolvedShadow,
  ResolvedSoftEdge,
} from './types.js'

/** Visible-blur radius (pt) → Gaussian σ (pt). */
export const blurToStdDev = (blurRad: number): number => Math.max(0, blurRad) / 2

export function resolveShadow(s: OuterShadow | InnerShadow): ResolvedShadow {
  const theta = degToRad(s.dir)
  return {
    inner: s.kind === 'innerShadow',
    dx: s.dist * Math.cos(theta),
    dy: s.dist * Math.sin(theta),
    stdDev: blurToStdDev(s.blurRad),
    color: s.color,
    alpha: s.alpha ?? 1,
  }
}

/**
 * PowerPoint's glow is not a plain blur of the silhouette: measured off an
 * export (`rad` 12 pt), it is the full colour for ~`rad/2` past the edge, then
 * an erf falloff with σ ≈ `rad/6` — gone by ~`rad`. A blur with σ = `rad/2`
 * starts at half strength right at the edge.
 */
export const resolveGlow = (g: Glow): ResolvedGlow => ({
  spread: Math.max(0, g.rad) / 2,
  stdDev: Math.max(0, g.rad) / 6,
  color: g.color,
  alpha: g.alpha ?? 1,
})

export const resolveSoftEdge = (e: SoftEdge): ResolvedSoftEdge => ({
  stdDev: blurToStdDev(e.rad),
})

export const resolveReflection = (r: Reflection): ResolvedReflection => ({
  dy: r.dist,
  stdDev: blurToStdDev(r.blurRad),
  startAlpha: r.startAlpha ?? 0.5,
  endAlpha: r.endAlpha ?? 0,
})

export interface ResolvedEffects {
  shadows: ResolvedShadow[]
  glow?: ResolvedGlow
  softEdge?: ResolvedSoftEdge
  reflection?: ResolvedReflection
}

/** Resolve a whole `a:effectLst` into grouped, renderer-ready values. */
export function resolveEffects(effects: readonly Effect[]): ResolvedEffects {
  const out: ResolvedEffects = { shadows: [] }
  for (const e of effects) {
    switch (e.kind) {
      case 'outerShadow':
      case 'innerShadow':
        out.shadows.push(resolveShadow(e))
        break
      case 'glow':
        out.glow = resolveGlow(e)
        break
      case 'softEdge':
        out.softEdge = resolveSoftEdge(e)
        break
      case 'reflection':
        out.reflection = resolveReflection(e)
        break
    }
  }
  return out
}
