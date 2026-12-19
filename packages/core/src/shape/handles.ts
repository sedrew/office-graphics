/**
 * shape/handles.ts — a preset's adjust handles (`a:ahLst`), in a form an ODF
 * `draw:handle` exporter can use directly.
 *
 * For every handle: where it sits (`a:pos`), which adjust value it moves along
 * each axis (`gdRefX` / `gdRefY` for `a:ahXY`, `gdRefR` / `gdRefAng` for
 * `a:ahPolar`) and the allowed range — both SYMBOLICALLY (the definition's
 * guide names / literals, for an exporter that writes the guides as
 * `draw:equation`s) and EVALUATED for a box and an `adj[]`. Each driven
 * adjust value carries its index in the preset's `a:avLst` (= the ODF
 * `draw:modifiers` index, `$n`) and its slot in our public `adj[]`.
 *
 * The data is ECMA-376's (`presetShapeDefinitions.xml`): the embedded
 * definitions (`PRESET_DEFS`) and, for presets whose geometry is hand-built,
 * their handles alone (`PRESET_HANDLE_DEFS`). Alias presets use the handles
 * of the preset they are written as (`snipRect` → `octagon`, `cube2` → `cube`,
 * `arc2` → `arc`).
 *
 * Units: raw DrawingML (positions in the box, fractions ×100000, angles in
 * 60000ths of a degree from 3 o'clock, clockwise). A polar handle's pole is
 * the shape centre (`hc`, `vc`) — DrawingML does not name one; this is how
 * LibreOffice imports `a:ahPolar` (not checked against PowerPoint).
 */
import type { Pt } from '../path/types.js'
import { evalGuides, type GuideEnv } from './guides.js'
import type { DefHandle, DefOperand, PresetHandleSource } from './preset-def.js'
import { PRESET_DEFS } from './preset-defs-data.js'
import { PRESET_HANDLE_DEFS } from './preset-handles-data.js'
import { PRESET_NAMES, presetAdjToOoxml, presetGuideSlots } from './presets.js'

/** One adjust value a handle drives along one axis. */
export interface PresetHandleAxis {
  /** The adjust guide's name (`a:avLst/a:gd/@name`). */
  guide: string
  /** Its index in the preset's `a:avLst` — the ODF `draw:modifiers` index (`$n`). */
  avIndex: number
  /** Its slot in the public `adj[]` (`resolvePreset` / `ShapeSpec.adj`); −1 when `adj[]` does not expose it. */
  slot: number
  /** The range bounds as the definition writes them (a guide name or a literal); absent = unbounded. */
  minOp?: DefOperand
  maxOp?: DefOperand
  /** …evaluated for the box, raw units; absent = unbounded. */
  min?: number
  max?: number
}

export interface PresetHandle {
  kind: 'xy' | 'polar'
  /** `a:pos` as written: guide names / literals (x, y). */
  posOp: [DefOperand, DefOperand]
  /** …evaluated in the `w × h` box. */
  pos: Pt
  /** `a:ahXY`: the adjust values moved along x / y. */
  x?: PresetHandleAxis
  y?: PresetHandleAxis
  /** `a:ahPolar`: the adjust values moved by radius / angle. */
  r?: PresetHandleAxis
  ang?: PresetHandleAxis
  /** `a:ahPolar`: the pole, the shape centre. */
  center?: Pt
}

export interface PresetHandleOpts {
  /** The box, raw units. Default 21600 × 21600 (ODF's default `draw:viewBox`). */
  w?: number
  h?: number
  /** The public `adj[]` (as `resolvePreset` takes it); missing slots keep the defaults. */
  adj?: readonly (number | null | undefined)[]
}

/** Our alias presets → the DrawingML preset they are written as. */
const ALIAS: Record<string, string> = { snipRect: 'octagon', cube2: 'cube', arc2: 'arc' }

/** ±2147483647 in a handle range means "no limit". */
const UNBOUNDED = 2147483647

function source(name: string): PresetHandleSource | undefined {
  const n = ALIAS[name] ?? name
  return (PRESET_DEFS as Record<string, PresetHandleSource | undefined>)[n] ?? PRESET_HANDLE_DEFS[n]
}

/**
 * The adjust handles of preset `name` — position, range and the adjust value
 * each one drives (by `a:avLst` index and public `adj[]` slot), symbolically
 * and evaluated. `[]` for a preset without handles, `undefined` for an
 * unknown name.
 */
export function presetHandles(name: string, opts: PresetHandleOpts = {}): PresetHandle[] | undefined {
  const src = source(name)
  if (!src) return (PRESET_NAMES as readonly string[]).includes(name) ? [] : undefined
  const w = opts.w ?? 21600
  const h = opts.h ?? 21600
  const seed: Record<string, number> = {}
  for (const g of src.av) seed[g.name] = Number(g.fmla.trim().split(/\s+/)[1])
  // our own defaults (`snipRect` keeps its snip, not `octagon`'s) and the given adj[]
  Object.assign(seed, presetAdjToOoxml(name, opts.adj ?? []) ?? {})
  const env: GuideEnv = evalGuides(w, h, src.gd, seed)
  const value = (op: DefOperand): number => {
    if (op in env) return env[op]
    const n = Number(op)
    return Number.isNaN(n) ? 0 : n
  }
  const slots = presetGuideSlots(name) ?? []
  const axis = (guide: string | undefined, lo?: DefOperand, hi?: DefOperand): PresetHandleAxis | undefined => {
    if (!guide) return undefined
    const bound = (op?: DefOperand) => (op == null || Math.abs(Number(op)) === UNBOUNDED ? undefined : op)
    const minOp = bound(lo)
    const maxOp = bound(hi)
    return {
      guide,
      avIndex: src.av.findIndex((g) => g.name === guide),
      slot: slots.find((s) => s.guide === guide)?.slot ?? -1,
      ...(minOp != null ? { minOp, min: value(minOp) } : {}),
      ...(maxOp != null ? { maxOp, max: value(maxOp) } : {}),
    }
  }
  return src.ah.map((a: DefHandle): PresetHandle => {
    const base = { posOp: a.pos, pos: { x: value(a.pos[0]), y: value(a.pos[1]) } }
    if (a.kind === 'xy') {
      const x = axis(a.gdRefX, a.minX, a.maxX)
      const y = axis(a.gdRefY, a.minY, a.maxY)
      return { kind: 'xy', ...base, ...(x ? { x } : {}), ...(y ? { y } : {}) }
    }
    const r = axis(a.gdRefR, a.minR, a.maxR)
    const ang = axis(a.gdRefAng, a.minAng, a.maxAng)
    return { kind: 'polar', ...base, ...(r ? { r } : {}), ...(ang ? { ang } : {}), center: { x: w / 2, y: h / 2 } }
  })
}
