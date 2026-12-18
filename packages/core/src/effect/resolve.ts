/**
 * effect/resolve.ts — effect model → renderer-ready numbers. Pure.
 *
 * Measured on PowerPoint 16.93 (`shapes/tests/powerpoint/effects.sh`, PDF at
 * 4 px / pt, erf fits of edge profiles):
 *  - every blur (`outerShdw` / `innerShdw` `blurRad`, `a:blur` `rad`,
 *    `reflection` `blurRad`) is a Gaussian with σ = rad / 3 (4 → 1.39,
 *    10 → 3.31, 20 → 6.70; blur 5 → 1.64, 12 → 4.04);
 *  - `glow`: the full colour for rad / 2 past the edge, then an erf with
 *    σ = rad / 6;
 *  - `softEdge`: an erf edge whose half level sits (rad − 1.1) pt inside the
 *    outline with σ = 0.34 · rad (rad 2 / 5 / 8 / 12 / 20, ≤ 0.35 pt);
 *  - shadow / reflection `sx sy kx ky` about `algn`: skew first (on the
 *    original coordinates), then scale — `kx` 30° with `sy` −50 % moves the far
 *    edge by h · tan 30° (40 pt on 70);
 *  - `prstShdw`: see `PRESET_SHADOWS`.
 * Direction/distance decompose the usual way: dx = dist·cos θ, dy = dist·sin θ.
 */
import type { Box } from '../geometry/types.js'
import { degToRad } from '../math/units.js'
import { resolveColorSpec, type ColorContext } from '../color/color.js'
import type {
  Affine,
  Blur,
  Effect,
  EffectDag,
  FillOverlay,
  Glow,
  InnerShadow,
  OuterShadow,
  PresetShadow,
  RectAlign,
  Reflection,
  SoftEdge,
  ResolvedBlur,
  ResolvedFillOverlay,
  ResolvedGlow,
  ResolvedReflection,
  ResolvedShadow,
  ResolvedSoftEdge,
} from './types.js'

/** Visible-blur radius (pt) → Gaussian σ (pt): rad / 3 (PowerPoint, measured). */
export const blurToStdDev = (blurRad: number): number => Math.max(0, blurRad) / 3

const IDENTITY = { sx: 1, sy: 1, kx: 0, ky: 0, algn: 'b' as RectAlign }

export function resolveShadow(s: OuterShadow | InnerShadow, ctx?: ColorContext): ResolvedShadow {
  const theta = degToRad(s.dir)
  const c = resolveColorSpec(s.color, ctx)
  const out: ResolvedShadow = {
    inner: s.kind === 'innerShadow',
    dx: s.dist * Math.cos(theta),
    dy: s.dist * Math.sin(theta),
    stdDev: blurToStdDev(s.blurRad),
    color: c.hex,
    alpha: (s.alpha ?? 1) * c.alpha,
  }
  if (s.kind === 'outerShadow') {
    const t = { sx: s.sx ?? 1, sy: s.sy ?? 1, kx: s.kx ?? 0, ky: s.ky ?? 0, algn: s.algn ?? 'b' }
    if (t.sx !== 1 || t.sy !== 1 || t.kx || t.ky) out.transform = t
    if (s.rotWithShape) out.rotWithShape = true
  }
  return out
}

/**
 * The 20 preset shadows as measured (an outline shape, so every corner shows):
 * each is one or two hard copies of the silhouette; `k` multiplies the offset,
 * `a` the alpha of a copy. Presets PowerPoint 16.93 draws identically share a
 * row (1 2 5 6 14; 3 = 11; 4 = 12; 7 = 15; 8 = 16; 17 = 18).
 */
export const PRESET_SHADOWS: Record<number, { sx?: number; sy?: number; kx?: number; algn?: RectAlign; k?: number; a?: number }[]> = {
  1: [{}],
  2: [{}],
  3: [{ sy: 0.5, kx: 41, algn: 'b' }],
  4: [{ sy: 0.5, kx: -41, algn: 'b' }],
  5: [{}],
  6: [{}],
  7: [{ sy: -0.5, kx: 41, algn: 'b' }],
  8: [{ sy: -0.5, kx: -41, algn: 'b' }],
  9: [{ sx: 0.75, sy: 0.75, algn: 'tl' }],
  10: [{ sx: 1.25, sy: 1.25, algn: 'br' }],
  11: [{ sy: 0.5, kx: 41, algn: 'b' }],
  12: [{ sy: 0.5, kx: -41, algn: 'b' }],
  13: [{ k: 2, a: 0.6 }, {}],
  14: [{}],
  15: [{ sy: -0.5, kx: 41, algn: 'b' }],
  16: [{ sy: -0.5, kx: -41, algn: 'b' }],
  17: [{ k: -1, a: 0.6 }, {}],
  18: [{ k: -1, a: 0.6 }, {}],
  19: [{ sy: 0.5, algn: 'b' }],
  20: [{ sy: -1, algn: 'b' }],
}

/** A preset shadow → the hard outer shadows it draws (back to front). */
export function resolvePresetShadow(p: PresetShadow, ctx?: ColorContext): ResolvedShadow[] {
  const c = resolveColorSpec(p.color, ctx)
  const theta = degToRad(p.dir)
  const alpha = (p.alpha ?? 1) * c.alpha
  return (PRESET_SHADOWS[p.preset] ?? PRESET_SHADOWS[1]).map((q) => {
    const k = q.k ?? 1
    const t = { sx: q.sx ?? 1, sy: q.sy ?? 1, kx: q.kx ?? 0, ky: 0, algn: q.algn ?? 'b' }
    return {
      inner: false,
      dx: k * p.dist * Math.cos(theta),
      dy: k * p.dist * Math.sin(theta),
      stdDev: 0,
      color: c.hex,
      alpha: alpha * (q.a ?? 1),
      ...(t.sx !== 1 || t.sy !== 1 || t.kx ? { transform: t } : {}),
    }
  })
}

/**
 * PowerPoint's glow is not a plain blur of the silhouette: measured off an
 * export (`rad` 12 pt), it is the full colour for ~`rad/2` past the edge, then
 * an erf falloff with σ ≈ `rad/6` — gone by ~`rad`. A blur with σ = `rad/2`
 * starts at half strength right at the edge.
 */
export const resolveGlow = (g: Glow, ctx?: ColorContext): ResolvedGlow => {
  const c = resolveColorSpec(g.color, ctx)
  return {
    spread: Math.max(0, g.rad) / 2,
    stdDev: Math.max(0, g.rad) / 6,
    color: c.hex,
    alpha: (g.alpha ?? 1) * c.alpha,
  }
}

export const resolveSoftEdge = (e: SoftEdge): ResolvedSoftEdge => ({
  inset: Math.max(0, e.rad - 1.1),
  stdDev: Math.max(0, e.rad) * 0.34,
})

export const resolveBlur = (b: Blur): ResolvedBlur => ({ stdDev: blurToStdDev(b.rad), grow: b.grow !== false })

export const resolveReflection = (r: Reflection): ResolvedReflection => {
  const theta = degToRad(r.dir ?? 90)
  return {
    dx: r.dist * Math.cos(theta),
    dy: r.dist * Math.sin(theta),
    stdDev: blurToStdDev(r.blurRad),
    startAlpha: r.startAlpha ?? 0.5,
    endAlpha: r.endAlpha ?? 0,
    startPos: r.startPos ?? 0,
    endPos: r.endPos ?? 1,
    fadeDir: r.fadeDir ?? 90,
    transform: { sx: r.sx ?? 1, sy: r.sy ?? -1, kx: r.kx ?? 0, ky: r.ky ?? 0, algn: r.algn ?? 'bl' },
    rotWithShape: r.rotWithShape === true,
  }
}

export function resolveFillOverlay(f: FillOverlay, ctx?: ColorContext): ResolvedFillOverlay {
  const v = f.fill
  if ('color' in v) {
    const c = resolveColorSpec(v.color, ctx)
    return { blend: f.blend, fill: { color: c.hex, alpha: (v.alpha ?? 1) * c.alpha } }
  }
  return {
    blend: f.blend,
    fill: {
      angle: v.angle,
      stops: v.stops.map((s) => {
        const c = resolveColorSpec(s.color, ctx)
        const a = (s.alpha ?? 1) * c.alpha
        return { offset: s.offset, color: c.hex, ...(a < 1 ? { alpha: a } : {}) }
      }),
    },
  }
}

/** A resolved `a:effectDag` node: the children in order (`sib`: composited, `tree`: chained). */
export interface ResolvedDag {
  type: 'sib' | 'tree'
  nodes: (
    | { kind: 'shadow'; shadow: ResolvedShadow }
    | { kind: 'glow'; glow: ResolvedGlow }
    | { kind: 'softEdge'; softEdge: ResolvedSoftEdge }
    | { kind: 'blur'; blur: ResolvedBlur }
    | { kind: 'fillOverlay'; fillOverlay: ResolvedFillOverlay }
    | { kind: 'dag'; dag: ResolvedDag }
  )[]
}

export function resolveDag(d: EffectDag, ctx?: ColorContext): ResolvedDag {
  const nodes: ResolvedDag['nodes'] = []
  for (const e of d.effects) {
    switch (e.kind) {
      case 'outerShadow':
      case 'innerShadow':
        nodes.push({ kind: 'shadow', shadow: resolveShadow(e, ctx) })
        break
      case 'presetShadow':
        for (const s of resolvePresetShadow(e, ctx)) nodes.push({ kind: 'shadow', shadow: s })
        break
      case 'glow':
        nodes.push({ kind: 'glow', glow: resolveGlow(e, ctx) })
        break
      case 'softEdge':
        nodes.push({ kind: 'softEdge', softEdge: resolveSoftEdge(e) })
        break
      case 'blur':
        nodes.push({ kind: 'blur', blur: resolveBlur(e) })
        break
      case 'fillOverlay':
        nodes.push({ kind: 'fillOverlay', fillOverlay: resolveFillOverlay(e, ctx) })
        break
      case 'effectDag':
        nodes.push({ kind: 'dag', dag: resolveDag(e, ctx) })
        break
      // reflection: no graph form here (it needs the shape's geometry)
    }
  }
  return { type: d.type, nodes }
}

export interface ResolvedEffects {
  /** Outer (preset ones expanded) and inner shadows, in list order. */
  shadows: ResolvedShadow[]
  glow?: ResolvedGlow
  softEdge?: ResolvedSoftEdge
  reflection?: ResolvedReflection
  blur?: ResolvedBlur
  fillOverlay?: ResolvedFillOverlay
  /** `a:effectDag` — replaces everything else (and the shape itself). */
  dag?: ResolvedDag
}

/** Resolve a whole `a:effectLst` (or an `a:effectDag`) into grouped, renderer-ready values. */
export function resolveEffects(effects: readonly Effect[], ctx?: ColorContext): ResolvedEffects {
  const out: ResolvedEffects = { shadows: [] }
  for (const e of effects) {
    switch (e.kind) {
      case 'outerShadow':
      case 'innerShadow':
        out.shadows.push(resolveShadow(e, ctx))
        break
      case 'presetShadow':
        out.shadows.push(...resolvePresetShadow(e, ctx))
        break
      case 'glow':
        out.glow = resolveGlow(e, ctx)
        break
      case 'softEdge':
        out.softEdge = resolveSoftEdge(e)
        break
      case 'reflection':
        out.reflection = resolveReflection(e)
        break
      case 'blur':
        out.blur = resolveBlur(e)
        break
      case 'fillOverlay':
        out.fillOverlay = resolveFillOverlay(e, ctx)
        break
      case 'effectDag':
        out.dag = resolveDag(e, ctx)
        break
    }
  }
  return out
}

// ── geometry: the silhouette's map for shadows / reflections ────────────────

/** The anchor point of `algn` on a box. */
export function alignPoint(b: Box, algn: RectAlign): { x: number; y: number } {
  const fx = algn === 'tl' || algn === 'l' || algn === 'bl' ? 0 : algn === 'tr' || algn === 'r' || algn === 'br' ? 1 : 0.5
  const fy = algn === 'tl' || algn === 't' || algn === 'tr' ? 0 : algn === 'bl' || algn === 'b' || algn === 'br' ? 1 : 0.5
  return { x: b.x + b.w * fx, y: b.y + b.h * fy }
}

export const mul = (m: Affine, n: Affine): Affine => [
  m[0] * n[0] + m[2] * n[1],
  m[1] * n[0] + m[3] * n[1],
  m[0] * n[2] + m[2] * n[3],
  m[1] * n[2] + m[3] * n[3],
  m[0] * n[4] + m[2] * n[5] + m[4],
  m[1] * n[4] + m[3] * n[5] + m[5],
]

export const applyAffine = (m: Affine, p: { x: number; y: number }) => ({ x: m[0] * p.x + m[2] * p.y + m[4], y: m[1] * p.x + m[3] * p.y + m[5] })

const rotation = (deg: number, cx: number, cy: number): Affine => {
  const a = degToRad(deg)
  const c = Math.cos(a)
  const s = Math.sin(a)
  return [c, s, -s, c, cx - c * cx + s * cy, cy - s * cx - c * cy]
}

/**
 * The page-space map that turns the drawn shape (already turned by
 * `rotation` about its box centre) into its shadow / reflection: skew, then
 * scale about `algn`, then the offset. In the page frame (anchored on the
 * turned shape's bounding box) unless `rotWithShape` — then in the shape's
 * own frame, offset included.
 *
 * `frames` are the silhouette's own bounding boxes — PowerPoint anchors
 * `algn` on them, not on the shape box (measured: a custGeom diamond inset in
 * its box mirrors about its own lowest point; an ellipse turned 30° with `sy`
 * 50 % about `b` keeps its shadow inside the ellipse's lowest point):
 * `own` unturned (in the shape's frame), `turned` in page space. Without them
 * the shape box / the turned box's corners stand in — exact for a rectangle.
 */
export function effectAffine(
  box: Box,
  t: { sx: number; sy: number; kx: number; ky: number; algn: RectAlign },
  dx: number,
  dy: number,
  rotationDeg = 0,
  rotWithShape = false,
  frames: { own?: Box; turned?: Box } = {},
): Affine {
  const cx = box.x + box.w / 2
  const cy = box.y + box.h / 2
  const turned = rotationDeg % 360 !== 0
  // the frame's box: the shape's own (rotWithShape) or the turned shape's bounding box
  let frame = frames.own ?? box
  if (turned && !rotWithShape && frames.turned) frame = frames.turned
  else if (turned && !rotWithShape) {
    const R = rotation(rotationDeg, cx, cy)
    const pts = [
      { x: box.x, y: box.y },
      { x: box.x + box.w, y: box.y },
      { x: box.x, y: box.y + box.h },
      { x: box.x + box.w, y: box.y + box.h },
    ].map((p) => applyAffine(R, p))
    const xs = pts.map((p) => p.x)
    const ys = pts.map((p) => p.y)
    frame = { x: Math.min(...xs), y: Math.min(...ys), w: Math.max(...xs) - Math.min(...xs), h: Math.max(...ys) - Math.min(...ys) }
  }
  const a = alignPoint(frame, t.algn)
  const tx = Math.tan(degToRad(t.kx))
  const ty = Math.tan(degToRad(t.ky))
  // T(a) · S · K · T(−a), K = [[1 tan kx] [tan ky 1]] applied first
  const K: Affine = [1, ty, tx, 1, 0, 0]
  const S: Affine = [t.sx, 0, 0, t.sy, 0, 0]
  let M = mul([1, 0, 0, 1, a.x, a.y], mul(S, mul(K, [1, 0, 0, 1, -a.x, -a.y])))
  M = mul([1, 0, 0, 1, dx, dy], M)
  if (turned && rotWithShape) {
    // in the shape's frame: R · M · R⁻¹ (the drawn shape is already turned)
    M = mul(rotation(rotationDeg, cx, cy), mul(M, rotation(-rotationDeg, cx, cy)))
  }
  return M
}
