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
import { presetAdjToOoxml } from '@office-graphics/core/shape/index.js'
import { toD } from '@office-graphics/core/path/to-d.js'
import { arcsToCubics } from '@office-graphics/core/path/ops.js'
import type { BlipEffect, ColorSpec, CustomPath, Fill, FillToRect, LineEnd, PictureFill, ShapeSpec } from './spec.js'
import { resolveColorSpec, toOoxmlColor } from '@office-graphics/core/color/index.js'
import { resolveGeometry } from './geometry.js'
import { DEFAULT_FILL } from './render.js'
import type { Effect, EffectDag, FillOverlay, InnerShadow, OuterShadow, PresetShadow, RectAlign, Reflection } from '@office-graphics/core/effect/types.js'

export type DrawingMLGeometry =
  | { preset: string; av?: Record<string, number> }
  /** `custGeom`: each path in its own `w × h` space (SVG `d`), stretched to the shape box. */
  | { custom: { d: string; w: number; h: number; fill?: CustomPath['fill']; stroke?: false }[] }

/**
 * The colour element to write when the spec's colour is not a plain hex — a
 * theme / preset / system / HSL / scRGB colour or one with transforms:
 * `<a:{el} {attrs}>` + one `<a:{name} val=…/>` per mod (OOXML units). The
 * field's `color` is then the resolved hex (for writers without themes) and
 * its `alpha` is the field's own alpha only (the element's mods carry the rest).
 */
export type DrawingMLColor = ReturnType<typeof toOoxmlColor>

export type GradientStopML = { offset: number; color: string; alpha?: number; clr?: DrawingMLColor }

export type DrawingMLFill =
  | { type: 'none' }
  | { type: 'solid'; color: string; alpha?: number; clr?: DrawingMLColor }
  /**
   * `a:gradFill`: `a:lin` (`angle`, `@scaled`) or `a:path` (`path` + `a:fillToRect`
   * = `focus`), `a:tileRect` = `tile`, `@rotWithShape`. Rects are fractions inset
   * from the box (×100000 in the XML).
   */
  | {
      type: 'gradient'
      angle: number
      stops: GradientStopML[]
      scaled?: boolean
      path?: 'circle' | 'rect' | 'shape'
      focus?: FillToRect
      tile?: FillToRect
      rotWithShape?: boolean
    }
  /**
   * `a:blipFill`: the picture (`a:blip/@r:embed` — the writer embeds `src`),
   * its effects in order (colours as given — `toOoxmlColor` writes them),
   * `a:srcRect` = `crop`, then `a:tile` or `a:stretch/a:fillRect` = `stretch`.
   */
  | {
      type: 'picture'
      src: string
      effects?: BlipEffect[]
      crop?: FillToRect
      stretch?: FillToRect
      tile?: PictureFill['tile']
      rotWithShape?: boolean
      alpha?: number
    }
  /** `a:grpFill`. */
  | { type: 'group' }
  /** `a:pattFill/@prst` + `a:fgClr` / `a:bgClr`. */
  | { type: 'pattern'; preset: string; fg: string; bg: string; fgClr?: DrawingMLColor; bgClr?: DrawingMLColor }

export interface DrawingMLLine {
  color: string
  clr?: DrawingMLColor
  /** pt */
  width: number
  alpha?: number
  /** `a:custDash`, pt (on / off) — when the dash isn't a preset. */
  dash?: number[]
  /** `a:prstDash/@val`. */
  prstDash?: string
  cap?: 'butt' | 'round' | 'square'
  join?: 'miter' | 'round' | 'bevel'
  /** `a:miter/@lim` (OOXML units: 800000 = 8). */
  miterLim?: number
  /** `@cmpd`. */
  compound?: string
  /** `@algn`. */
  align?: 'ctr' | 'in'
  /** `a:headEnd` / `a:tailEnd`: type + `w` / `len` sizes. */
  headEnd?: { type: string; w: string; len: string }
  tailEnd?: { type: string; w: string; len: string }
  /** The line's own fill when it isn't a colour: `a:gradFill` / `a:pattFill` (replaces `color`). */
  fill?: Exclude<DrawingMLFill, { type: 'none' } | { type: 'solid' }>
}

export interface DrawingMLShadow {
  color: string
  clr?: DrawingMLColor
  alpha: number
  /** pt */
  blur: number
  /** pt */
  dist: number
  /** degrees clockwise from +x */
  dir: number
  /** `a:outerShdw` only — scale (1 = 100 %), skew (degrees), their anchor; present when not the identity. */
  sx?: number
  sy?: number
  kx?: number
  ky?: number
  algn?: RectAlign
  /** `a:outerShdw/@rotWithShape`. Ours defaults to false (OOXML: true), so a writer must always write it. */
  rotWithShape?: boolean
}

export interface DrawingMLGlow {
  color: string
  clr?: DrawingMLColor
  alpha: number
  /** pt */
  rad: number
}

/**
 * `a:reflection`. The optional fields carry the effect's own geometry; absent
 * = the plain mirror below the shape (`dir` 90°, `fadeDir` 90°, `stPos` 0,
 * `endPos` 100 %, `sx` 100 %, `sy` −100 %, `algn="bl"`, `rotWithShape` 0).
 */
export interface DrawingMLReflection {
  /** pt */
  blur: number
  /** pt */
  dist: number
  /** 0..1 at the top / bottom of the reflection */
  startAlpha: number
  endAlpha: number
  /** 0..1 */
  startPos?: number
  endPos?: number
  /** degrees */
  fadeDir?: number
  dir?: number
  sx?: number
  sy?: number
  kx?: number
  ky?: number
  algn?: RectAlign
  rotWithShape?: boolean
}

/** `a:prstShdw` — `preset` 1..20 (`shdw<n>`). */
export interface DrawingMLPresetShadow {
  preset: number
  color: string
  clr?: DrawingMLColor
  alpha: number
  /** pt */
  dist: number
  /** degrees */
  dir: number
}

/** `a:fillOverlay` — `fill` is `a:solidFill` or a linear `a:gradFill`. */
export interface DrawingMLFillOverlay {
  blend: 'over' | 'mult' | 'screen' | 'darken' | 'lighten'
  fill: Extract<DrawingMLFill, { type: 'solid' } | { type: 'gradient' }>
}

/** One child of an `a:effectDag` (`el` = the DrawingML element name). */
export type DrawingMLEffect =
  | { el: 'outerShdw' | 'innerShdw'; value: DrawingMLShadow }
  | { el: 'glow'; value: DrawingMLGlow }
  | { el: 'softEdge'; rad: number }
  | { el: 'reflection'; value: DrawingMLReflection }
  | { el: 'blur'; rad: number; grow: boolean }
  | { el: 'prstShdw'; value: DrawingMLPresetShadow }
  | { el: 'fillOverlay'; value: DrawingMLFillOverlay }
  | { el: 'effectDag'; value: DrawingMLEffectDag }

/** `a:effectDag` (`a:cont` with `type`): its children in order. */
export interface DrawingMLEffectDag {
  type: 'sib' | 'tree'
  effects: DrawingMLEffect[]
}

/**
 * `a:effectLst`, one field per element; a writer emits them in schema order
 * (blur, fillOverlay, glow, innerShdw, outerShdw, prstShdw, reflection,
 * softEdge). `effectDag` replaces the list (`EG_EffectProperties` is a
 * choice): when it is set, the list fields are absent.
 */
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
  /** `a:blur` */
  blur?: { rad: number; grow: boolean }
  /** `a:prstShdw` */
  presetShadow?: DrawingMLPresetShadow
  /** `a:fillOverlay` */
  fillOverlay?: DrawingMLFillOverlay
  /** `a:effectDag` — instead of the list */
  effectDag?: DrawingMLEffectDag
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

/** A colour field: the resolved hex + alpha, and the exact element when it isn't a plain hex. */
function colorOf(c: ColorSpec, alpha: number | undefined, ctx: ShapeSpec['theme']): { color: string; alpha?: number; clr?: DrawingMLColor } {
  const plain = typeof c === 'string' && /^#?[0-9a-f]{6}$/i.test(c.trim())
  if (plain) return { color: c as string, ...(alpha != null && alpha < 1 ? { alpha } : {}) }
  const r = resolveColorSpec(c, ctx)
  const own = toOoxmlColor(c)
  // phClr is only meaningful inside a style reference — write what it resolved to
  const clr = own.el === 'schemeClr' && own.attrs.val === 'phClr' ? toOoxmlColor(r.hex) : own
  return { color: r.hex, ...(alpha != null && alpha < 1 ? { alpha } : {}), ...(clr.el !== 'srgbClr' || clr.mods.length ? { clr } : {}) }
}

function fillOf(f: Fill | null | undefined, ctx: ShapeSpec['theme']): DrawingMLFill {
  if (f === null) return { type: 'none' }
  const v = f ?? { type: 'solid' as const, color: DEFAULT_FILL }
  if (v.type === 'solid') return { type: 'solid', ...colorOf(v.color, v.alpha, ctx) }
  if (v.type === 'pattern') {
    const fg = colorOf(v.fg ?? '#000000', undefined, ctx)
    const bg = colorOf(v.bg ?? '#FFFFFF', undefined, ctx)
    return { type: 'pattern', preset: v.preset, fg: fg.color, bg: bg.color, ...(fg.clr ? { fgClr: fg.clr } : {}), ...(bg.clr ? { bgClr: bg.clr } : {}) }
  }
  if (v.type === 'group') return { type: 'group' }
  if (v.type === 'picture')
    return {
      type: 'picture',
      src: v.src,
      ...(v.effects?.length ? { effects: v.effects } : {}),
      ...(v.crop ? { crop: v.crop } : {}),
      ...(v.tile ? { tile: v.tile } : v.stretch ? { stretch: v.stretch } : {}),
      ...(v.rotWithShape === false ? { rotWithShape: false } : {}),
      ...(v.alpha != null && v.alpha < 1 ? { alpha: v.alpha } : {}),
    }
  const stops = v.stops.map((s) => ({ offset: s.offset, ...colorOf(s.color, s.alpha, ctx) }))
  const rws = v.rotWithShape === false ? { rotWithShape: false } : {}
  if (v.type === 'pathGradient') return { type: 'gradient', angle: 0, stops, path: v.path, ...(v.focus ? { focus: v.focus } : {}), ...rws }
  return { type: 'gradient', angle: v.angle, stops, ...(v.scaled === false ? { scaled: false } : {}), ...(v.tile ? { tile: v.tile } : {}), ...rws }
}

const end = (e: LineEnd | undefined) => (e && e.type !== 'none' ? { type: e.type, w: e.w ?? 'med', len: e.len ?? 'med' } : undefined)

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
  const dag = fx.find((e) => e.kind === 'effectDag')
  return {
    geometry,
    fill: fillOf(spec.fill, spec.theme),
    ...(spec.stroke
      ? {
          line: {
            ...colorOf(spec.stroke.color, spec.stroke.alpha, spec.theme),
            width: spec.stroke.width ?? 1,
            ...(typeof spec.stroke.dash === 'string'
              ? spec.stroke.dash !== 'solid' ? { prstDash: spec.stroke.dash } : {}
              : spec.stroke.dash?.length ? { dash: spec.stroke.dash } : {}),
            ...(spec.stroke.cap ? { cap: spec.stroke.cap } : {}),
            ...(spec.stroke.join ? { join: spec.stroke.join } : {}),
            ...(spec.stroke.miterLimit != null ? { miterLim: Math.round(spec.stroke.miterLimit * 100000) } : {}),
            ...(spec.stroke.compound && spec.stroke.compound !== 'sng' ? { compound: spec.stroke.compound } : {}),
            ...(spec.stroke.align === 'in' ? { align: 'in' as const } : {}),
            ...(end(spec.stroke.head) ? { headEnd: end(spec.stroke.head) } : {}),
            ...(end(spec.stroke.tail) ? { tailEnd: end(spec.stroke.tail) } : {}),
            ...(spec.stroke.paint ? { fill: fillOf(spec.stroke.paint, spec.theme) as NonNullable<DrawingMLLine['fill']> } : {}),
          },
        }
      : {}),
    ...(dag && dag.kind === 'effectDag' ? { effectDag: dagOf(dag, spec.theme) } : effectList(fx, spec.theme)),
    ...(spec.rotation ? { rotation: spec.rotation } : {}),
    ...(spec.flipH ? { flipH: true } : {}),
    ...(spec.flipV ? { flipV: true } : {}),
  }
}

type Theme = ShapeSpec['theme']
const isId = (v: number | undefined, id: number) => v == null || Math.abs(v - id) < 1e-9

function shadowOf(e: OuterShadow | InnerShadow, ctx: Theme): DrawingMLShadow {
  const base = { ...colorOf(e.color, undefined, ctx), alpha: e.alpha ?? 1, blur: e.blurRad, dist: e.dist, dir: e.dir }
  if (e.kind === 'innerShadow') return base
  const shaped = !isId(e.sx, 1) || !isId(e.sy, 1) || !isId(e.kx, 0) || !isId(e.ky, 0)
  return {
    ...base,
    ...(shaped ? { sx: e.sx ?? 1, sy: e.sy ?? 1, kx: e.kx ?? 0, ky: e.ky ?? 0, algn: e.algn ?? 'b' } : {}),
    ...(e.rotWithShape ? { rotWithShape: true } : {}),
  }
}

function reflectionOf(e: Reflection): DrawingMLReflection {
  const out: DrawingMLReflection = { blur: e.blurRad, dist: e.dist, startAlpha: e.startAlpha ?? 0.5, endAlpha: e.endAlpha ?? 0 }
  const own: [keyof DrawingMLReflection, number | string | boolean | undefined, number | string | boolean][] = [
    ['startPos', e.startPos, 0],
    ['endPos', e.endPos, 1],
    ['fadeDir', e.fadeDir, 90],
    ['dir', e.dir, 90],
    ['sx', e.sx, 1],
    ['sy', e.sy, -1],
    ['kx', e.kx, 0],
    ['ky', e.ky, 0],
    ['algn', e.algn, 'bl'],
    ['rotWithShape', e.rotWithShape, false],
  ]
  for (const [k, v, d] of own) if (v != null && v !== d) (out as unknown as Record<string, unknown>)[k] = v
  return out
}

function overlayOf(e: FillOverlay, ctx: Theme): DrawingMLFillOverlay {
  const f = e.fill
  return {
    blend: e.blend,
    fill:
      'stops' in f
        ? { type: 'gradient', angle: f.angle, stops: f.stops.map((s) => ({ offset: s.offset, ...colorOf(s.color, s.alpha, ctx) })) }
        : { type: 'solid', ...colorOf(f.color, f.alpha, ctx) },
  }
}

function presetShadowOf(e: PresetShadow, ctx: Theme): DrawingMLPresetShadow {
  return { preset: e.preset, ...colorOf(e.color, undefined, ctx), alpha: e.alpha ?? 1, dist: e.dist, dir: e.dir }
}

/** The `a:effectLst` fields — the first effect of each kind (as the renderer draws them). */
function effectList(fx: readonly Effect[], ctx: Theme): Partial<DrawingMLShape> {
  const first = <K extends Effect['kind']>(k: K) => fx.find((e): e is Extract<Effect, { kind: K }> => e.kind === k)
  const shadow = first('outerShadow')
  const inner = first('innerShadow')
  const glow = first('glow')
  const soft = first('softEdge')
  const refl = first('reflection')
  const blur = first('blur')
  const prst = first('presetShadow')
  const over = first('fillOverlay')
  return {
    ...(shadow ? { shadow: shadowOf(shadow, ctx) } : {}),
    ...(inner ? { innerShadow: shadowOf(inner, ctx) } : {}),
    ...(glow ? { glow: { ...colorOf(glow.color, undefined, ctx), alpha: glow.alpha ?? 1, rad: glow.rad } } : {}),
    ...(soft ? { softEdge: soft.rad } : {}),
    ...(refl ? { reflection: reflectionOf(refl) } : {}),
    ...(blur ? { blur: { rad: blur.rad, grow: blur.grow ?? true } } : {}),
    ...(prst ? { presetShadow: presetShadowOf(prst, ctx) } : {}),
    ...(over ? { fillOverlay: overlayOf(over, ctx) } : {}),
  }
}

function dagOf(d: EffectDag, ctx: Theme): DrawingMLEffectDag {
  return {
    type: d.type,
    effects: d.effects.map((e): DrawingMLEffect => {
      switch (e.kind) {
        case 'outerShadow':
          return { el: 'outerShdw', value: shadowOf(e, ctx) }
        case 'innerShadow':
          return { el: 'innerShdw', value: shadowOf(e, ctx) }
        case 'glow':
          return { el: 'glow', value: { ...colorOf(e.color, undefined, ctx), alpha: e.alpha ?? 1, rad: e.rad } }
        case 'softEdge':
          return { el: 'softEdge', rad: e.rad }
        case 'reflection':
          return { el: 'reflection', value: reflectionOf(e) }
        case 'blur':
          return { el: 'blur', rad: e.rad, grow: e.grow ?? true }
        case 'presetShadow':
          return { el: 'prstShdw', value: presetShadowOf(e, ctx) }
        case 'fillOverlay':
          return { el: 'fillOverlay', value: overlayOf(e, ctx) }
        case 'effectDag':
          return { el: 'effectDag', value: dagOf(e, ctx) }
      }
    }),
  }
}
