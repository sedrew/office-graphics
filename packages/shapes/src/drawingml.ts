/**
 * drawingml.ts — `ShapeSpec` → the DrawingML description of the same shape
 * (`p:spPr`: geometry, fill, line, effects, xfrm), as plain data.
 *
 * The twin of `renderShapeSVG` for writers that emit a native Office object
 * instead of a picture (a pptx / docx writer maps this 1:1 onto its own
 * library: preset + `avLst`, `custGeom`, `solidFill` / `gradFill`, `ln`,
 * `effectLst`: `glow`, `innerShdw`, `outerShdw`, `reflection`, `softEdge`). Units: pt for sizes, OOXML raw values for `av` (fractions
 * ×100000, angles in 60000ths of a degree) — `presetAdjToOoxml` from `core`.
 *
 * Our alias presets are written as the DrawingML preset they draw
 * (`snipRect` → `octagon`, `cube2` → `cube`, `arc2` → `arc`).
 *
 * Custom outlines carry only `M L C Z`: SVG arcs are converted to cubics
 * (`arcsToCubics`), since DrawingML has no endpoint arc.
 *
 * Geometry a preset can't carry exactly (a non-`round` rect-family
 * `cornerStyle`, `custom`, or `adj` on a preset without a known guide
 * mapping) is written as `custGeom` of the resolved outline.
 */
import { presetAdjToOoxml } from 'core/shape/index.js'
import { toD } from 'core/path/to-d.js'
import { arcsToCubics } from 'core/path/ops.js'
import type { CustomPath, Fill, ShapeSpec } from './spec.js'
import { resolveGeometry } from './geometry.js'
import { DEFAULT_FILL } from './render.js'

export type DrawingMLGeometry =
  | { preset: string; av?: Record<string, number> }
  /** `custGeom`: each path in its own `w × h` space (SVG `d`), stretched to the shape box. */
  | { custom: { d: string; w: number; h: number; fill?: CustomPath['fill']; stroke?: false }[] }

export type DrawingMLFill =
  | { type: 'none' }
  | { type: 'solid'; color: string; alpha?: number }
  | { type: 'gradient'; angle: number; stops: { offset: number; color: string; alpha?: number }[] }

export interface DrawingMLLine {
  color: string
  /** pt */
  width: number
  alpha?: number
  dash?: number[]
  cap?: 'butt' | 'round' | 'square'
  join?: 'miter' | 'round' | 'bevel'
}

export interface DrawingMLShadow {
  color: string
  alpha: number
  /** pt */
  blur: number
  /** pt */
  dist: number
  /** degrees clockwise from +x */
  dir: number
}

export interface DrawingMLGlow {
  color: string
  alpha: number
  /** pt */
  rad: number
}

/** `a:reflection` — a vertical mirror below the shape (`dir` 90°, `sy` −100 %, `algn="bl"`). */
export interface DrawingMLReflection {
  /** pt */
  blur: number
  /** pt */
  dist: number
  /** 0..1 at the top / bottom of the reflection */
  startAlpha: number
  endAlpha: number
}

/** `a:effectLst`, one field per element; a writer emits them in schema order (glow, innerShdw, outerShdw, reflection, softEdge). */
export interface DrawingMLShape {
  geometry: DrawingMLGeometry
  fill: DrawingMLFill
  line?: DrawingMLLine
  /** `a:outerShdw` */
  shadow?: DrawingMLShadow
  /** `a:innerShdw` */
  innerShadow?: DrawingMLShadow
  glow?: DrawingMLGlow
  /** `a:softEdge/@rad`, pt */
  softEdge?: number
  reflection?: DrawingMLReflection
  rotation?: number
  flipH?: boolean
  flipV?: boolean
}

/** Our preset names that are not ECMA-376 presets → the DrawingML `prst` they are written as. */
const PRST_ALIAS: Record<string, string> = { snipRect: 'octagon', cube2: 'cube', arc2: 'arc' }
/** Guides an alias needs when its own default differs from the aliased preset's (octagon: 29289). */
const ALIAS_DEFAULT_AV: Record<string, Record<string, number>> = { snipRect: { adj: 16667 } }

/** Rect-family presets whose corners a preset guide can express only with the plain `round` profile. */
const CORNER_PRESETS = new Set(['roundRect', 'round1Rect', 'round2SameRect', 'round2DiagRect', 'snipRect', 'snip2DiagRect', 'snipRoundRect'])

function fillOf(f: Fill | null | undefined): DrawingMLFill {
  if (f === null) return { type: 'none' }
  const v = f ?? { type: 'solid' as const, color: DEFAULT_FILL }
  if (v.type === 'solid') return { type: 'solid', color: v.color, ...(v.alpha != null && v.alpha < 1 ? { alpha: v.alpha } : {}) }
  return { type: 'gradient', angle: v.angle, stops: v.stops.map((s) => ({ ...s })) }
}

function presetGeometry(preset: string, av: Record<string, number> | undefined): DrawingMLGeometry {
  const all = { ...ALIAS_DEFAULT_AV[preset], ...av }
  return { preset: PRST_ALIAS[preset] ?? preset, ...(Object.keys(all).length ? { av: all } : {}) }
}

export function toDrawingML(spec: ShapeSpec): DrawingMLShape {
  let geometry: DrawingMLGeometry
  const cs = spec.cornerStyle
  const presetCorners = !cs || cs === 'round' || (cs === 'snip' && spec.preset.startsWith('snip'))
  if (spec.custom) {
    geometry = {
      custom: spec.custom.paths.map((p) => ({
        d: toD(arcsToCubics(p.cmds)),
        w: p.w,
        h: p.h,
        ...(p.fill && p.fill !== 'norm' ? { fill: p.fill } : {}),
        ...(p.stroke === false ? { stroke: false as const } : {}),
      })),
    }
  } else if (CORNER_PRESETS.has(spec.preset) && !presetCorners && cs !== 'sharp') {
    // smooth / squircle / scoop corners have no preset guide — the exact outline
    geometry = { custom: [{ d: toD(arcsToCubics(resolveGeometry(spec).path)), w: spec.w, h: spec.h }] }
  } else if (cs === 'sharp' && CORNER_PRESETS.has(spec.preset)) {
    geometry = { preset: 'rect' }
  } else {
    const av = spec.adj?.length ? presetAdjToOoxml(spec.preset, spec.adj) : undefined
    geometry = spec.adj?.length && !av
      ? // adjusted, but no known guide mapping for this preset — keep the exact outline
        { custom: [{ d: toD(arcsToCubics(resolveGeometry(spec).path)), w: spec.w, h: spec.h }] }
      : presetGeometry(spec.preset, av)
  }

  const fx = spec.effects ?? []
  const shadow = fx.find((e) => e.kind === 'outerShadow')
  const inner = fx.find((e) => e.kind === 'innerShadow')
  const glow = fx.find((e) => e.kind === 'glow')
  const soft = fx.find((e) => e.kind === 'softEdge')
  const refl = fx.find((e) => e.kind === 'reflection')
  return {
    geometry,
    fill: fillOf(spec.fill),
    ...(spec.stroke
      ? {
          line: {
            color: spec.stroke.color,
            width: spec.stroke.width ?? 1,
            ...(spec.stroke.alpha != null && spec.stroke.alpha < 1 ? { alpha: spec.stroke.alpha } : {}),
            ...(spec.stroke.dash?.length ? { dash: spec.stroke.dash } : {}),
            ...(spec.stroke.cap ? { cap: spec.stroke.cap } : {}),
            ...(spec.stroke.join ? { join: spec.stroke.join } : {}),
          },
        }
      : {}),
    ...(shadow && shadow.kind === 'outerShadow'
      ? { shadow: { color: shadow.color, alpha: shadow.alpha ?? 1, blur: shadow.blurRad, dist: shadow.dist, dir: shadow.dir } }
      : {}),
    ...(inner && inner.kind === 'innerShadow'
      ? { innerShadow: { color: inner.color, alpha: inner.alpha ?? 1, blur: inner.blurRad, dist: inner.dist, dir: inner.dir } }
      : {}),
    ...(glow && glow.kind === 'glow' ? { glow: { color: glow.color, alpha: glow.alpha ?? 1, rad: glow.rad } } : {}),
    ...(soft && soft.kind === 'softEdge' ? { softEdge: soft.rad } : {}),
    ...(refl && refl.kind === 'reflection'
      ? { reflection: { blur: refl.blurRad, dist: refl.dist, startAlpha: refl.startAlpha ?? 0.5, endAlpha: refl.endAlpha ?? 0 } }
      : {}),
    ...(spec.rotation ? { rotation: spec.rotation } : {}),
    ...(spec.flipH ? { flipH: true } : {}),
    ...(spec.flipV ? { flipV: true } : {}),
  }
}
