/**
 * spec.ts — the shape input model.
 *
 * A `ShapeSpec` is a *struct*, not DrawingML XML — the same relationship
 * `charts` has with `ChartSpec`. Field names and defaults track PowerPoint:
 * `preset` is a `prstGeom/@prst` subset, `adj` are the 0..1 adjust fractions,
 * omitted values fall back to PowerPoint's.
 */
import type { PresetName, DefPathFill, PresetDash, Compound, LineEnd, PresetPatternName, FillToRect, TileAlign } from '@office-graphics/core/shape/index.js'
import type { Effect } from '@office-graphics/core/effect/index.js'
import type { PathCmd } from '@office-graphics/core/geometry/types.js'
import type { ColorSpec, ColorContext } from '@office-graphics/core/color/index.js'

export type { PresetName, PresetDash, Compound, LineEnd, PresetPatternName, FillToRect, TileAlign }
export type { Effect }
export type { ColorSpec, ColorContext }

/** How the rect-family corners are drawn. */
export type CornerStyle =
  | 'sharp'
  | 'round' // PowerPoint quarter-circle (default for the *Rect presets)
  | 'snip' // straight chamfer
  | 'smooth' // Figma / iOS-style Bézier smoothing
  | 'squircle' // alias of 'smooth' with heavier default smoothing
  | 'scoop' // concave

export interface SolidFill {
  type: 'solid'
  /** `#RRGGBB`, or any DrawingML colour (`{ scheme: 'accent1', mods: [['lumMod', 0.75]] }`, `'tx1'`, `'dkBlue'` …). */
  color: ColorSpec
  /** 0..1. Default 1. */
  alpha?: number
}

export interface LinearGradientFill {
  type: 'linearGradient'
  /** Degrees clockwise from +x (DrawingML `a:lin/@ang`). */
  angle: number
  stops: { offset: number; color: ColorSpec; alpha?: number }[]
  /** `a:lin/@scaled` — the angle turns with the shape's proportions. Default true. */
  scaled?: boolean
  /** `a:tileRect` — the gradient spans this sub-rectangle (fractions inset) and mirrors past it. */
  tile?: FillToRect
  /** `@rotWithShape` — turn with the shape. Default true. */
  rotWithShape?: boolean
}

/**
 * `a:gradFill` + `a:path`: a `circle` (radial), `rect` (concentric rectangles)
 * or `shape` (concentric outlines) gradient out from the focus (`a:fillToRect`,
 * fractions inset from the box; default its centre). Stop 0 is the focus.
 */
export interface PathGradientFill {
  type: 'pathGradient'
  path: 'circle' | 'rect' | 'shape'
  stops: { offset: number; color: ColorSpec; alpha?: number }[]
  focus?: FillToRect
  /** `@rotWithShape`. Default true. */
  rotWithShape?: boolean
}

/** `a:blip` effects (CT_Blip children); fractions for percentages, degrees for angles, pt for lengths. */
export type BlipEffect =
  | { type: 'alphaBiLevel'; thresh: number }
  | { type: 'alphaCeiling' }
  | { type: 'alphaFloor' }
  | { type: 'alphaInv'; color?: ColorSpec }
  | { type: 'alphaMod'; effects: BlipEffect[] }
  | { type: 'alphaModFix'; amt: number }
  | { type: 'alphaRepl'; a: number }
  | { type: 'biLevel'; thresh: number }
  | { type: 'blur'; rad: number; grow?: boolean }
  | { type: 'clrChange'; from: ColorSpec; to: ColorSpec; useAlpha?: boolean }
  | { type: 'clrRepl'; color: ColorSpec }
  | { type: 'duotone'; colors: [ColorSpec, ColorSpec] }
  | { type: 'fillOverlay'; blend: 'over' | 'mult' | 'screen' | 'darken' | 'lighten'; color: ColorSpec }
  | { type: 'grayscl' }
  /**
   * As PowerPoint draws it: `hue` degrees added; `sat` and `lum` are scales
   * (1 = 100000 = unchanged) applied SWAPPED — `sat` to the lightness, `lum`
   * to the saturation. Omitted = the schema's 0: black.
   */
  | { type: 'hsl'; hue?: number; sat?: number; lum?: number }
  | { type: 'lum'; bright?: number; contrast?: number }
  | { type: 'tint'; hue?: number; amt?: number }

/** `a:blipFill` — a picture: stretched into the box (`a:fillRect`) or tiled (`a:tile`), optionally cropped (`a:srcRect`). */
export interface PictureFill {
  type: 'picture'
  /** The picture: a URL or a data URI. */
  src: string
  /** Its natural size, pt — what a 100 % tile is (px × 72 / dpi). Default: the shape's box. */
  size?: { w: number; h: number }
  /** `a:stretch/a:fillRect` — fractions inset from the box (negative = past it). Default the whole box. */
  stretch?: FillToRect
  /** `a:srcRect` — the part of the picture used, fractions cropped off each side. */
  crop?: FillToRect
  /** `a:tile` — tx / ty pt, sx / sy fractions (1 = natural size). Replaces `stretch`. */
  tile?: { tx?: number; ty?: number; sx?: number; sy?: number; flip?: 'none' | 'x' | 'y' | 'xy'; algn?: TileAlign }
  effects?: BlipEffect[]
  /** `@rotWithShape`. Default true. */
  rotWithShape?: boolean
  /** 0..1. */
  alpha?: number
}

/** `a:grpFill` — the enclosing group's fill (`RenderOpts.groupFill`). */
export interface GroupFill {
  type: 'group'
}

/**
 * `a:pattFill` — one of the 54 preset 8 × 8 patterns (1 pt pixels, anchored
 * to the drawing's origin as PowerPoint anchors them to the slide's).
 */
export interface PatternFill {
  type: 'pattern'
  preset: PresetPatternName
  /** Default black. */
  fg?: ColorSpec
  /** Default white. */
  bg?: ColorSpec
}

export type Fill = SolidFill | LinearGradientFill | PatternFill | PathGradientFill | PictureFill | GroupFill

export interface Stroke {
  color: ColorSpec
  /** pt. Default 1. */
  width?: number
  alpha?: number
  /** Dash: a preset (`'dash'`, `'sysDot'` … — multiples of the width) or on / off lengths in pt (`custDash`). */
  dash?: number[] | PresetDash
  cap?: 'butt' | 'round' | 'square'
  /** Default `round` (PowerPoint, when `a:ln` has no join element). */
  join?: 'miter' | 'round' | 'bevel'
  /** `a:miter/@lim` as a ratio (800000 → 8). Default 8. */
  miterLimit?: number
  /** `@cmpd` — double / thick-thin / thin-thick / triple line. Default `sng`. */
  compound?: Compound
  /** `@algn` — `in`: the whole width inside the outline. Default `ctr`. */
  align?: 'ctr' | 'in'
  /** `a:headEnd` — at the path's start. */
  head?: LineEnd
  /** `a:tailEnd` — at the path's end. */
  tail?: LineEnd
  /** `a:gradFill` / `a:pattFill` on the line — replaces `color`. */
  paint?: LinearGradientFill | PatternFill
}

export interface ShapeSpec {
  preset: PresetName
  /** Size, pt. */
  w: number
  h: number
  /** Adjust values, 0..1 fractions. Preset defaults fill the gaps. */
  adj?: number[]
  /** Rect-family corner style. Ignored by non-rect presets. */
  cornerStyle?: CornerStyle
  /** Corner smoothing 0..1 for `cornerStyle: 'smooth' | 'squircle'`. */
  cornerSmoothing?: number
  fill?: Fill | null
  /** SVG fill rule. Default `nonzero`; use `evenodd` for self-intersecting geometry. */
  fillRule?: 'nonzero' | 'evenodd'
  stroke?: Stroke | null
  effects?: Effect[]
  /** Rotation about the shape centre, degrees clockwise. */
  rotation?: number
  /** Mirror about the vertical / horizontal centre line (DrawingML `xfrm/@flipH|@flipV`). */
  flipH?: boolean
  flipV?: boolean
  /**
   * Custom geometry (DrawingML `a:custGeom`) — replaces `preset` (kept only as
   * a nominal name). Each path lives in its own `w × h` space and is stretched
   * to the shape's box, as in a `custGeom` path list. For outlines that are not
   * in the preset catalogue; the named ones live in `catalog.ts`.
   */
  custom?: CustomGeometry
  /**
   * What theme colours resolve to: the theme's colours (default Office 2013+),
   * the colour map (`bg1` → `lt1` …) and `phClr` — the colour a style
   * reference fills in for `schemeClr val="phClr"`.
   */
  theme?: ColorContext
}

export interface CustomGeometry {
  paths: CustomPath[]
}

export interface CustomPath {
  cmds: PathCmd[]
  w: number
  h: number
  /** `a:path/@fill`: `norm` (default) filled, `none` stroke-only detail, `lighten*` / `darken*` a shaded face. */
  fill?: DefPathFill
  /** `a:path/@stroke`. Default true. */
  stroke?: boolean
}
