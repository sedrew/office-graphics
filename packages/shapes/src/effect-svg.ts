/**
 * effect-svg.ts — `ResolvedEffects` (from `core/effect`) → an SVG `<filter>`.
 *
 * `core` did the math (offsets, `stdDev`); this file is the only place that
 * knows SVG filter primitives. Supported now: outer shadow(s) (`feDropShadow`,
 * chained), inner shadow (the `feComposite operator="out"` trick) and glow.
 * `softEdge` and `reflection` are recognised but not yet emitted.
 */
import type { Box } from 'core/geometry/types.js'
import type { ResolvedEffects, ResolvedShadow } from 'core/effect/index.js'

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;')
const n = (v: number) => (Object.is(Math.round(v * 1000) / 1000, -0) ? '0' : String(Math.round(v * 1000) / 1000))

export interface FilterResult {
  id: string
  markup: string
  /** Outset the shape's viewport needs so the effect isn't clipped, pt. */
  pad: number
}

function outerShadow(s: ResolvedShadow): { prim: string; pad: number } {
  return {
    prim:
      `<feDropShadow dx="${n(s.dx)}" dy="${n(s.dy)}" stdDeviation="${n(s.stdDev)}" ` +
      `flood-color="${esc(s.color)}" flood-opacity="${n(s.alpha)}"/>`,
    pad: Math.hypot(s.dx, s.dy) + 3 * s.stdDev,
  }
}

/**
 * Inner shadow: the inverted alpha, blurred and offset, flooded, cut to the
 * shape — then merged OVER the shape (the previous primitive's result, i.e.
 * the source or an earlier shadow), not instead of it.
 */
function innerShadow(s: ResolvedShadow, i: number): { prim: string; pad: number } {
  const r = `is${i}`
  return {
    prim:
      // an `in`-less merge node is the previous primitive's result (SourceGraphic first)
      `<feMerge result="${r}p"><feMergeNode/></feMerge>` +
      `<feComponentTransfer in="SourceAlpha" result="${r}a"><feFuncA type="table" tableValues="1 0"/></feComponentTransfer>` +
      `<feGaussianBlur in="${r}a" stdDeviation="${n(s.stdDev)}" result="${r}b"/>` +
      `<feOffset in="${r}b" dx="${n(s.dx)}" dy="${n(s.dy)}" result="${r}c"/>` +
      `<feFlood flood-color="${esc(s.color)}" flood-opacity="${n(s.alpha)}" result="${r}d"/>` +
      `<feComposite in="${r}d" in2="${r}c" operator="in" result="${r}e"/>` +
      `<feComposite in="${r}e" in2="SourceGraphic" operator="in" result="${r}f"/>` +
      `<feMerge><feMergeNode in="${r}p"/><feMergeNode in="${r}f"/></feMerge>`,
    // the inverted alpha is the OUTSIDE of the shape — the filter region must
    // reach past the offset + blur, or only a thin ring outside gets blurred in
    pad: Math.hypot(s.dx, s.dy) + 3 * s.stdDev,
  }
}

export function buildFilter(fx: ResolvedEffects, _bbox: Box, idBase: string): FilterResult | null {
  const prims: string[] = []
  let pad = 0

  if (fx.glow) {
    prims.push(
      `<feGaussianBlur in="SourceAlpha" stdDeviation="${n(fx.glow.stdDev)}" result="glowb"/>` +
        `<feFlood flood-color="${esc(fx.glow.color)}" flood-opacity="${n(fx.glow.alpha)}" result="glowc"/>` +
        `<feComposite in="glowc" in2="glowb" operator="in" result="glow"/>` +
        `<feMerge><feMergeNode in="glow"/><feMergeNode in="SourceGraphic"/></feMerge>`,
    )
    pad = Math.max(pad, 3 * fx.glow.stdDev)
  }

  fx.shadows.forEach((s, i) => {
    const built = s.inner ? innerShadow(s, i) : outerShadow(s)
    prims.push(built.prim)
    pad = Math.max(pad, built.pad)
  })

  if (prims.length === 0) return null

  const id = `${idBase}-fx`
  const p = Math.ceil(pad) + 2
  const markup =
    // sRGB like CSS shadows and PowerPoint: the linearRGB default renders a
    // translucent shadow visibly lighter than the same shadow anywhere else
    `<filter id="${id}" filterUnits="userSpaceOnUse" color-interpolation-filters="sRGB" ` +
    `x="${n(_bbox.x - p)}" y="${n(_bbox.y - p)}" ` +
    `width="${n(_bbox.w + 2 * p)}" height="${n(_bbox.h + 2 * p)}">${prims.join('')}</filter>`
  return { id, markup, pad: p }
}
