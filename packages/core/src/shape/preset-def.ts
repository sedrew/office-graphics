/**
 * shape/preset-def.ts — evaluate a DrawingML preset shape definition.
 *
 * A `PresetDef` is the data form of one entry of ECMA-376's
 * `presetShapeDefinitions.xml`: adjust-value defaults (`avLst`), guide formulas
 * (`gdLst`), adjust handles (`ahLst`), the text rectangle and the path list.
 * `evalPresetDef` runs the guides through `evalGuides` and lowers the path
 * templates to `PathCmd[]` — the reference geometry the hand-written builders
 * in `presets.ts` are checked against.
 *
 * Units are the definition's own: adjust values are raw guide values
 * (fractions ×100000, angles in 60000ths of a degree from +x, clockwise).
 */
import type { Box, PathCmd, Pt } from '../path/types.js'
import { drawmlArcTo } from '../math/arc.js'
import { evalGuides, type Guide, type GuideEnv } from './guides.js'

/** A coordinate / radius / angle operand: a guide name or a number literal. */
export type DefOperand = string

export type DefPathCmd =
  | { op: 'moveTo'; pt: [DefOperand, DefOperand] }
  | { op: 'lnTo'; pt: [DefOperand, DefOperand] }
  | { op: 'arcTo'; wR: DefOperand; hR: DefOperand; stAng: DefOperand; swAng: DefOperand }
  | { op: 'quadBezTo'; pts: [DefOperand, DefOperand][] }
  | { op: 'cubicBezTo'; pts: [DefOperand, DefOperand][] }
  | { op: 'close' }

export type DefPathFill = 'norm' | 'none' | 'lighten' | 'lightenLess' | 'darken' | 'darkenLess'

export interface DefPath {
  /** Path-local coordinate space; omitted = shape units. */
  w?: number
  h?: number
  fill: DefPathFill
  stroke: boolean
  cmds: DefPathCmd[]
}

/** `a:ahXY` — a handle that slides along x and / or y. */
export interface DefHandleXY {
  kind: 'xy'
  gdRefX?: string
  minX?: DefOperand
  maxX?: DefOperand
  gdRefY?: string
  minY?: DefOperand
  maxY?: DefOperand
  pos: [DefOperand, DefOperand]
}

/** `a:ahPolar` — a handle that moves by radius and / or angle. */
export interface DefHandlePolar {
  kind: 'polar'
  gdRefR?: string
  minR?: DefOperand
  maxR?: DefOperand
  gdRefAng?: string
  minAng?: DefOperand
  maxAng?: DefOperand
  pos: [DefOperand, DefOperand]
}

export type DefHandle = DefHandleXY | DefHandlePolar

export interface PresetDef {
  name: string
  av: Guide[]
  gd: Guide[]
  ah: DefHandle[]
  rect?: { l: DefOperand; t: DefOperand; r: DefOperand; b: DefOperand }
  paths: DefPath[]
}

/** The part of a definition its adjust handles need: adjust values, guides, handles. */
export type PresetHandleSource = Pick<PresetDef, 'name' | 'av' | 'gd' | 'ah'>

export interface EvaluatedPath {
  fill: DefPathFill
  stroke: boolean
  path: PathCmd[]
}

/** One adjust handle, resolved: where it sits and what it drives. */
export interface EvaluatedHandle {
  kind: 'xy' | 'polar'
  pos: Pt
  /** Adjust name driven along each axis, with its allowed range (raw units). */
  x?: { adj: string; min: number; max: number }
  y?: { adj: string; min: number; max: number }
  r?: { adj: string; min: number; max: number }
  ang?: { adj: string; min: number; max: number }
}

export interface EvaluatedPreset {
  env: GuideEnv
  paths: EvaluatedPath[]
  textRect: Box
  handles: EvaluatedHandle[]
}

const operand = (tok: DefOperand, env: GuideEnv): number => {
  if (tok in env) return env[tok]
  const n = Number(tok)
  return Number.isNaN(n) ? 0 : n
}

/** Adjust defaults of a definition, raw units, in `avLst` order. */
export function presetDefDefaults(def: PresetDef): Record<string, number> {
  const out: Record<string, number> = {}
  for (const g of def.av) out[g.name] = Number(g.fmla.trim().split(/\s+/)[1])
  return out
}

/**
 * Evaluate a preset definition for a `w × h` box. `adj` overrides adjust values
 * by name (raw units); anything missing keeps the definition's default.
 */
export function evalPresetDef(
  def: PresetDef,
  inp: { w: number; h: number; adj?: Record<string, number> },
): EvaluatedPreset {
  const { w, h } = inp
  const seed = { ...presetDefDefaults(def), ...(inp.adj ?? {}) }
  const env = evalGuides(w, h, def.gd, seed)
  const v = (tok: DefOperand) => operand(tok, env)

  const paths = def.paths.map((p): EvaluatedPath => {
    const sx = p.w ? w / p.w : 1
    const sy = p.h ? h / p.h : 1
    const out: PathCmd[] = []
    let pen: Pt = { x: 0, y: 0 }
    let start: Pt = pen
    const pt = (q: [DefOperand, DefOperand]): Pt => ({ x: v(q[0]) * sx, y: v(q[1]) * sy })
    for (const c of p.cmds) {
      switch (c.op) {
        case 'moveTo':
          pen = start = pt(c.pt)
          out.push(['M', pen.x, pen.y])
          break
        case 'lnTo':
          pen = pt(c.pt)
          out.push(['L', pen.x, pen.y])
          break
        case 'arcTo': {
          const sw = v(c.swAng)
          // angles are visual angles in the PATH's own coordinate space, so the
          // arc is solved there and only then scaled to the shape box
          const wR = v(c.wR)
          const hR = v(c.hR)
          // A full-turn arc has coincident endpoints, which a single SVG `A`
          // cannot express — split the sweep so every piece is < 180°.
          const n = Math.max(1, Math.ceil(Math.abs(sw) / 9000000))
          let st = v(c.stAng)
          let loc: Pt = { x: pen.x / sx, y: pen.y / sy }
          for (let k = 0; k < n; k++) {
            const a = drawmlArcTo(loc, wR, hR, st, sw / n)
            loc = { x: a[6] as number, y: a[7] as number }
            pen = { x: loc.x * sx, y: loc.y * sy }
            out.push(['A', (a[1] as number) * sx, (a[2] as number) * sy, 0, a[4] as 0 | 1, a[5] as 0 | 1, pen.x, pen.y])
            st += sw / n
          }
          break
        }
        case 'quadBezTo': {
          const [q1, q2] = c.pts.map(pt)
          out.push([
            'C',
            pen.x + (2 / 3) * (q1.x - pen.x),
            pen.y + (2 / 3) * (q1.y - pen.y),
            q2.x + (2 / 3) * (q1.x - q2.x),
            q2.y + (2 / 3) * (q1.y - q2.y),
            q2.x,
            q2.y,
          ])
          pen = q2
          break
        }
        case 'cubicBezTo': {
          const [c1, c2, e] = c.pts.map(pt)
          out.push(['C', c1.x, c1.y, c2.x, c2.y, e.x, e.y])
          pen = e
          break
        }
        case 'close':
          out.push(['Z'])
          pen = start
          break
      }
    }
    return { fill: p.fill, stroke: p.stroke, path: out }
  })

  const rc = def.rect
  const l = rc ? v(rc.l) : 0
  const t = rc ? v(rc.t) : 0
  const textRect: Box = { x: l, y: t, w: (rc ? v(rc.r) : w) - l, h: (rc ? v(rc.b) : h) - t }

  const range = (adj: string | undefined, lo?: DefOperand, hi?: DefOperand) =>
    adj ? { adj, min: v(lo ?? '0'), max: v(hi ?? '0') } : undefined
  const handles = def.ah.map((a): EvaluatedHandle => {
    const pos = { x: v(a.pos[0]), y: v(a.pos[1]) }
    return a.kind === 'xy'
      ? { kind: 'xy', pos, x: range(a.gdRefX, a.minX, a.maxX), y: range(a.gdRefY, a.minY, a.maxY) }
      : { kind: 'polar', pos, r: range(a.gdRefR, a.minR, a.maxR), ang: range(a.gdRefAng, a.minAng, a.maxAng) }
  })

  return { env, paths, textRect, handles }
}
