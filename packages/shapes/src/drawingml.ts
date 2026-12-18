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
import type { BlipEffect, ColorSpec, CustomPath, Fill, FillToRect, LineEnd, PictureFill, ShapeSpec } from './spec.js'
import { resolveColorSpec, toOoxmlColor } from 'core/color/index.js'
import { resolveGeometry } from './geometry.js'
import { DEFAULT_FILL } from './render.js'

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
}

export interface DrawingMLGlow {
  color: string
  clr?: DrawingMLColor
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
  const shadow = fx.find((e) => e.kind === 'outerShadow')
  const inner = fx.find((e) => e.kind === 'innerShadow')
  const glow = fx.find((e) => e.kind === 'glow')
  const soft = fx.find((e) => e.kind === 'softEdge')
  const refl = fx.find((e) => e.kind === 'reflection')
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
    ...(shadow && shadow.kind === 'outerShadow'
      ? { shadow: { ...colorOf(shadow.color, undefined, spec.theme), alpha: shadow.alpha ?? 1, blur: shadow.blurRad, dist: shadow.dist, dir: shadow.dir } }
      : {}),
    ...(inner && inner.kind === 'innerShadow'
      ? { innerShadow: { ...colorOf(inner.color, undefined, spec.theme), alpha: inner.alpha ?? 1, blur: inner.blurRad, dist: inner.dist, dir: inner.dir } }
      : {}),
    ...(glow && glow.kind === 'glow' ? { glow: { ...colorOf(glow.color, undefined, spec.theme), alpha: glow.alpha ?? 1, rad: glow.rad } } : {}),
    ...(soft && soft.kind === 'softEdge' ? { softEdge: soft.rad } : {}),
    ...(refl && refl.kind === 'reflection'
      ? { reflection: { blur: refl.blurRad, dist: refl.dist, startAlpha: refl.startAlpha ?? 0.5, endAlpha: refl.endAlpha ?? 0 } }
      : {}),
    ...(spec.rotation ? { rotation: spec.rotation } : {}),
    ...(spec.flipH ? { flipH: true } : {}),
    ...(spec.flipV ? { flipV: true } : {}),
  }
}
