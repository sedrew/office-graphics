/**
 * api.ts — ergonomic builders that produce a `ShapeSpec`.
 *
 * Every optional field defaults to PowerPoint's: `roundedRect` radius is
 * 1/6 of the short side, `donut` hole is half the radius, arrow shaft/head
 * are half each, star points sit at the `star5` inner ratio. Pass a raw
 * `ShapeSpec` to `renderShapeSVG` when you need full control.
 */
import type { CornerStyle, Fill, ShapeSpec, Stroke } from './spec.js'

type StyleBits = { fill?: Fill | null; stroke?: Stroke | null; rotation?: number }
type Size = { w: number; h: number }

const PP_ROUND = 0.16667 // PowerPoint roundRect default adj

/** radius (pt) → 0..1 fraction of the short side, for the rect-family `adj`. */
const radFrac = (radiusPt: number | undefined, s: Size) =>
  radiusPt == null ? PP_ROUND : Math.max(0, radiusPt) / Math.min(s.w, s.h)

export function rect(o: Size & StyleBits): ShapeSpec {
  return { preset: 'rect', w: o.w, h: o.h, fill: o.fill, stroke: o.stroke, rotation: o.rotation }
}

export function roundedRect(
  o: Size &
    StyleBits & {
      /** Corner radius, pt. Default = 1/6 of the short side (PowerPoint). */
      radius?: number
      /** Which corners: default all four. */
      corners?: Partial<Record<'tl' | 'tr' | 'br' | 'bl', boolean>>
      /** 'round' (default) | 'smooth' | 'squircle' | 'snip' | 'scoop' | 'sharp'. */
      cornerStyle?: CornerStyle
      cornerSmoothing?: number
    },
): ShapeSpec {
  const f = radFrac(o.radius, o)
  const c = o.corners
  const all = !c
  const on = (k: 'tl' | 'tr' | 'br' | 'bl') => (all ? f : c[k] ? f : 0)

  // pick the preset that matches the requested corner mask (keeps `adj`
  // semantics intact for downstream OOXML mapping); fall back to per-corner
  // via round2DiagRect / round2SameRect where they fit, else roundRect.
  let preset: ShapeSpec['preset'] = 'roundRect'
  let adj: number[] | undefined = [f]
  if (!all) {
    const mask = [on('tl') > 0, on('tr') > 0, on('br') > 0, on('bl') > 0]
    const count = mask.filter(Boolean).length
    if (count === 4) {
      preset = 'roundRect'
      adj = [f]
    } else if (count === 1 && mask[1]) {
      preset = 'round1Rect'
      adj = [f]
    } else if (mask[0] && mask[1] && !mask[2] && !mask[3]) {
      preset = 'round2SameRect'
      adj = [f, 0]
    } else if (mask[0] && mask[2] && !mask[1] && !mask[3]) {
      preset = 'round2DiagRect'
      adj = [f, 0]
    } else {
      // arbitrary mask — approximate with roundRect on the short side
      preset = 'roundRect'
      adj = [f]
    }
  }

  return {
    preset,
    w: o.w,
    h: o.h,
    adj,
    cornerStyle: o.cornerStyle ?? 'round',
    cornerSmoothing: o.cornerSmoothing,
    fill: o.fill,
    stroke: o.stroke,
    rotation: o.rotation,
  }
}

/** Rounded rect with the macOS / Figma continuous-corner look. */
export const squircle = (o: Parameters<typeof roundedRect>[0]): ShapeSpec =>
  roundedRect({ ...o, cornerStyle: 'squircle' })

export function ellipse(o: Size & StyleBits): ShapeSpec {
  return { preset: 'ellipse', w: o.w, h: o.h, fill: o.fill, stroke: o.stroke, rotation: o.rotation }
}

export function triangle(o: Size & StyleBits & { apex?: number }): ShapeSpec {
  return {
    preset: 'triangle',
    w: o.w,
    h: o.h,
    adj: o.apex != null ? [o.apex] : undefined,
    fill: o.fill,
    stroke: o.stroke,
    rotation: o.rotation,
  }
}

export function chevron(o: Size & StyleBits & { notch?: number }): ShapeSpec {
  return {
    preset: 'chevron',
    w: o.w,
    h: o.h,
    adj: o.notch != null ? [o.notch] : undefined,
    fill: o.fill,
    stroke: o.stroke,
    rotation: o.rotation,
  }
}

export function arrow(
  o: Size & StyleBits & { dir?: 'right' | 'left' | 'up' | 'down'; shaft?: number; head?: number },
): ShapeSpec {
  const preset = (
    { right: 'rightArrow', left: 'leftArrow', up: 'upArrow', down: 'downArrow' } as const
  )[o.dir ?? 'right']
  const adj =
    o.shaft != null || o.head != null ? [o.shaft ?? 0.5, o.head ?? 0.5] : undefined
  return { preset, w: o.w, h: o.h, adj, fill: o.fill, stroke: o.stroke, rotation: o.rotation }
}

export function donut(o: Size & StyleBits & { hole?: number }): ShapeSpec {
  return {
    preset: 'donut',
    w: o.w,
    h: o.h,
    adj: o.hole != null ? [o.hole] : undefined,
    fill: o.fill,
    stroke: o.stroke,
    rotation: o.rotation,
  }
}

export function pie(o: Size & StyleBits & { start?: number; end?: number }): ShapeSpec {
  const adj = o.start != null || o.end != null ? [o.start ?? 0, o.end ?? 270] : undefined
  return { preset: 'pie', w: o.w, h: o.h, adj, fill: o.fill, stroke: o.stroke, rotation: o.rotation }
}

export function star(o: Size & StyleBits & { points?: 4 | 5 | 6; innerRatio?: number }): ShapeSpec {
  const preset = (`star${o.points ?? 5}` as 'star4' | 'star5' | 'star6')
  return {
    preset,
    w: o.w,
    h: o.h,
    adj: o.innerRatio != null ? [o.innerRatio] : undefined,
    fill: o.fill,
    stroke: o.stroke,
    rotation: o.rotation,
  }
}

export function polygon(o: Size & StyleBits & { sides: 5 | 6 }): ShapeSpec {
  return {
    preset: o.sides === 5 ? 'pentagon' : 'hexagon',
    w: o.w,
    h: o.h,
    fill: o.fill,
    stroke: o.stroke,
    rotation: o.rotation,
  }
}
