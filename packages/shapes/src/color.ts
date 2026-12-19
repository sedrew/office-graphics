/**
 * color.ts — resolve every colour of a `ShapeSpec` (fill, gradient stops,
 * stroke, effects) to sRGB hex against its `theme`, folding a colour's own
 * alpha (`alpha` transforms) into the field's `alpha`. The renderers work on
 * the result; `toDrawingML` also keeps the original element.
 */
import { resolveColorSpec, type ColorSpec } from '@office-graphics/core/color/index.js'
import type { Effect } from '@office-graphics/core/effect/index.js'
import type { BlipEffect, ShapeSpec } from './spec.js'

const mul = (a: number | undefined, b: number) => (b < 1 || a != null ? (a ?? 1) * b : undefined)

export function resolveShapeColors(spec: ShapeSpec): ShapeSpec {
  const ctx = spec.theme
  const r = (c: ColorSpec) => resolveColorSpec(c, ctx)
  const out: ShapeSpec = { ...spec }
  const f = spec.fill
  if (f && f.type === 'solid') {
    const c = r(f.color)
    out.fill = { ...f, color: c.hex, ...(mul(f.alpha, c.alpha) != null ? { alpha: mul(f.alpha, c.alpha) } : {}) }
  } else if (f && f.type === 'pattern') {
    out.fill = { ...f, fg: r(f.fg ?? '#000000').hex, bg: r(f.bg ?? '#FFFFFF').hex }
  } else if (f && f.type === 'picture' && f.effects) {
    out.fill = { ...f, effects: f.effects.map((e) => blipColors(e, (c) => r(c).hex)) }
  } else if (f && (f.type === 'linearGradient' || f.type === 'pathGradient')) {
    out.fill = {
      ...f,
      stops: f.stops.map((st) => {
        const c = r(st.color)
        const a = mul(st.alpha, c.alpha)
        return { ...st, color: c.hex, ...(a != null ? { alpha: a } : {}) }
      }),
    }
  }
  if (spec.stroke) {
    const c = r(spec.stroke.color)
    const a = mul(spec.stroke.alpha, c.alpha)
    const p = spec.stroke.paint
    const paint =
      p?.type === 'pattern'
        ? { ...p, fg: r(p.fg ?? '#000000').hex, bg: r(p.bg ?? '#FFFFFF').hex }
        : p?.type === 'linearGradient'
          ? { ...p, stops: p.stops.map((st) => ({ ...st, color: r(st.color).hex, ...(mul(st.alpha, r(st.color).alpha) != null ? { alpha: mul(st.alpha, r(st.color).alpha) } : {}) })) }
          : undefined
    out.stroke = { ...spec.stroke, color: c.hex, ...(a != null ? { alpha: a } : {}), ...(paint ? { paint } : {}) }
  }
  if (spec.effects)
    out.effects = spec.effects.map((e): Effect => {
      if (e.kind !== 'outerShadow' && e.kind !== 'innerShadow' && e.kind !== 'glow') return e
      const c = r(e.color)
      const a = mul(e.alpha, c.alpha)
      return { ...e, color: c.hex, ...(a != null ? { alpha: a } : {}) }
    })
  return out
}

/** A picture effect with its colours resolved. */
export function blipColors(e: BlipEffect, hex: (c: ColorSpec) => string): BlipEffect {
  switch (e.type) {
    case 'alphaInv':
      return e.color != null ? { ...e, color: hex(e.color) } : e
    case 'alphaMod':
      return { ...e, effects: e.effects.map((x) => blipColors(x, hex)) }
    case 'clrChange':
      return { ...e, from: hex(e.from), to: hex(e.to) }
    case 'clrRepl':
    case 'fillOverlay':
      return { ...e, color: hex(e.color) }
    case 'duotone':
      return { ...e, colors: [hex(e.colors[0]), hex(e.colors[1])] }
    default:
      return e
  }
}
