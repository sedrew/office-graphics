/**
 * effect-svg.ts — `ResolvedEffects` (from `core/effect`) → SVG.
 *
 * `core` did the math (offsets, σ, transforms); this file is the only place
 * that knows SVG filter primitives. The drawn shape is defined once
 * (`<g id="…-shape">` in `<defs>`, already turned / flipped) and the effects
 * are layered around it, back to front — as PowerPoint 16.93 composes them
 * (`shapes/tests/powerpoint/effects.sh`):
 *
 *   1. reflection — a `<use>` of (glow + shape) through the reflection's
 *      matrix, blurred, faded by a `<mask>` with a linear alpha ramp;
 *   2. outer / preset shadows — a `<use>` of the shape through each
 *      shadow's matrix (skew + scale about `algn`, offset), flooded with the
 *      colour and blurred in page space;
 *   3. glow — the silhouette grown (round corners) and blurred;
 *   (2–3 take the shape after `fillOverlay` + `blur` — a blurred shape casts a
 *   blurred shadow — but before the soft edge, which keeps its full shadow);
 *   4. the shape, modified: `fillOverlay` (an isolated group with
 *      `mix-blend-mode`), then `blur` (clipped to its box unless `grow`), then
 *      the inner shadow(s), then `softEdge` (round erode + blur as an alpha
 *      mask over all of it).
 *
 * `a:effectDag` replaces all of it: one filter graph over the shape whose
 * output is only what the children make (`sib`: merged, `tree`: chained).
 *
 * Filters run in sRGB (`color-interpolation-filters="sRGB"`), like CSS
 * shadows and PowerPoint: the linearRGB default renders a translucent shadow
 * visibly lighter.
 */
import type { Box, Pt } from '@office-graphics/core/geometry/types.js'
import { officeGradientStops } from '@office-graphics/core/color/index.js'
import { vectorEffectLayer, type VectorSilhouette } from './effect-vector.js'
import { effectAffine, applyAffine, type Affine, type ResolvedEffects, type ResolvedShadow, type ResolvedDag, type ResolvedGlow, type ResolvedSoftEdge, type ResolvedFillOverlay } from '@office-graphics/core/effect/index.js'

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;')
const n = (v: number) => (Object.is(Math.round(v * 1000) / 1000, -0) ? '0' : String(Math.round(v * 1000) / 1000))
const mat = (m: Affine) => `matrix(${m.map(n).join(' ')})`

export interface FilterResult {
  id: string
  markup: string
  /** Outset the shape's viewport needs so the effect isn't clipped, pt. */
  pad: number
}

/** Complementary error function (Abramowitz–Stegun 7.1.26, |ε| < 1.5e-7). */
function erfc(x: number): number {
  const t = 1 / (1 + 0.3275911 * Math.abs(x))
  const y = t * (0.254829592 + t * (-0.284496736 + t * (1.421413741 + t * (-1.453152027 + t * 1.061405429)))) * Math.exp(-x * x)
  return x >= 0 ? y : 2 - y
}

/**
 * The alpha of `input` grown by `r` with ROUND corners: blur, then a steep
 * alpha ramp centred on the level a straight edge's blur has at distance `r`.
 * `feMorphology` dilates with a square kernel — square corners on the glow.
 */
function dilate(r: number, result: string, input = 'SourceAlpha'): string {
  if (r <= 0) return `<feComponentTransfer in="${input}" result="${result}"><feFuncR type="table" tableValues="0 0"/><feFuncG type="table" tableValues="0 0"/><feFuncB type="table" tableValues="0 0"/></feComponentTransfer>`
  const sigma = r / 2
  const level = 0.5 * erfc(r / (sigma * Math.SQRT2))
  const slope = 25 / level
  return (
    `<feGaussianBlur in="${input}" stdDeviation="${n(sigma)}" result="${result}0"/>` +
    `<feComponentTransfer in="${result}0" result="${result}"><feFuncA type="linear" slope="${n(slope)}" intercept="${n(0.5 - slope * level)}"/></feComponentTransfer>`
  )
}

/** Glow only (no source): the grown silhouette, blurred, in the glow colour. */
function glowPrims(g: ResolvedGlow, input: string, r: string): string {
  return (
    dilate(g.spread, `${r}m`, input) +
    `<feGaussianBlur in="${r}m" stdDeviation="${n(g.stdDev)}" result="${r}b"/>` +
    `<feFlood flood-color="${esc(g.color)}" flood-opacity="${n(g.alpha)}" result="${r}c"/>` +
    `<feComposite in="${r}c" in2="${r}b" operator="in" result="${r}"/>`
  )
}

/** Inner shadow only, cut to `input`: its inverted alpha, blurred, offset against `dir`, flooded. */
function innerPrims(s: ResolvedShadow, input: string, r: string): string {
  return (
    `<feComponentTransfer in="${input}" result="${r}a"><feFuncA type="table" tableValues="1 0"/></feComponentTransfer>` +
    (s.stdDev > 0 ? `<feGaussianBlur in="${r}a" stdDeviation="${n(s.stdDev)}" result="${r}b"/>` : `<feMerge result="${r}b"><feMergeNode in="${r}a"/></feMerge>`) +
    // PowerPoint casts the inner shadow on the edge `dir` points to: the
    // outside moves AGAINST the offset to darken that edge
    `<feOffset in="${r}b" dx="${n(-s.dx)}" dy="${n(-s.dy)}" result="${r}c"/>` +
    `<feFlood flood-color="${esc(s.color)}" flood-opacity="${n(s.alpha)}" result="${r}d"/>` +
    `<feComposite in="${r}d" in2="${r}c" operator="in" result="${r}e"/>` +
    `<feComposite in="${r}e" in2="${input}" operator="in" result="${r}"/>`
  )
}

/**
 * The alpha of `input` shrunk by `r` with ROUND corners (the mirror of
 * `dilate`): blur, then a steep ramp at the level a straight edge's blur has
 * `r` inside. `feMorphology erode` (square kernel) eats a star's points far
 * more than PowerPoint does (alpha mass 403 vs 694; round: 643).
 */
function erode(r: number, result: string, input: string): string {
  if (r <= 0) return `<feMerge result="${result}"><feMergeNode in="${input}"/></feMerge>`
  const sigma = r / 2
  const level = 1 - 0.5 * erfc(r / (sigma * Math.SQRT2))
  const slope = 25 / (1 - level)
  return (
    `<feGaussianBlur in="${input}" stdDeviation="${n(sigma)}" result="${result}0"/>` +
    `<feComponentTransfer in="${result}0" result="${result}"><feFuncA type="linear" slope="${n(slope)}" intercept="${n(0.5 - slope * level)}"/></feComponentTransfer>`
  )
}

/** Soft edge: `input` cut by its own alpha shrunk by `inset` (round) and blurred (σ) — an erf edge `inset` inside. */
function softPrims(e: ResolvedSoftEdge, input: string, r: string): string {
  return (
    erode(e.inset, `${r}e`, input) +
    `<feGaussianBlur in="${r}e" stdDeviation="${n(e.stdDev)}" result="${r}m"/>` +
    `<feComposite in="${input}" in2="${r}m" operator="in" result="${r}"/>`
  )
}

const BLEND: Record<ResolvedFillOverlay['blend'], string> = { over: 'overlay', mult: 'multiply', screen: 'screen', darken: 'darken', lighten: 'lighten' }

/** A plain outer shadow inside a filter graph (dag): flood the input's alpha, offset, blur. */
function shadowPrims(s: ResolvedShadow, input: string, r: string): string {
  return (
    `<feFlood flood-color="${esc(s.color)}" flood-opacity="${n(s.alpha)}" result="${r}f"/>` +
    `<feComposite in="${r}f" in2="${input}" operator="in" result="${r}c"/>` +
    `<feOffset in="${r}c" dx="${n(s.dx)}" dy="${n(s.dy)}" result="${r}o"/>` +
    (s.stdDev > 0 ? `<feGaussianBlur in="${r}o" stdDeviation="${n(s.stdDev)}" result="${r}"/>` : `<feMerge result="${r}"><feMergeNode in="${r}o"/></feMerge>`)
  )
}

/** An `a:effectDag` as filter primitives over `input`; returns the result name. */
function dagPrims(d: ResolvedDag, input: string, k: { i: number }, out: string[]): string {
  const one = (node: ResolvedDag['nodes'][number], inp: string): string => {
    const r = `d${k.i++}`
    switch (node.kind) {
      case 'shadow':
        out.push(node.shadow.inner ? innerPrims(node.shadow, inp, r) : shadowPrims(node.shadow, inp, r))
        return r
      case 'glow':
        out.push(glowPrims(node.glow, inp, r))
        return r
      case 'softEdge':
        out.push(softPrims(node.softEdge, inp, r))
        return r
      case 'blur':
        out.push(`<feGaussianBlur in="${inp}" stdDeviation="${n(node.blur.stdDev)}" result="${r}"/>`)
        return r
      case 'fillOverlay': {
        const f = node.fillOverlay.fill
        const color = 'color' in f ? f.color : (f.stops[0]?.color ?? '#000000')
        const alpha = 'color' in f ? f.alpha : (f.stops[0]?.alpha ?? 1)
        out.push(
          `<feFlood flood-color="${esc(color)}" flood-opacity="${n(alpha)}" result="${r}f"/>` +
            `<feBlend in="${r}f" in2="${inp}" mode="${BLEND[node.fillOverlay.blend]}" result="${r}b"/>` +
            `<feComposite in="${r}b" in2="${inp}" operator="in" result="${r}"/>`,
        )
        return r
      }
      case 'dag':
        return dagPrims(node.dag, inp, k, out)
    }
  }
  if (d.type === 'tree') {
    let cur = input
    for (const node of d.nodes) cur = one(node, cur)
    return cur
  }
  const outs = d.nodes.map((node) => one(node, input))
  const r = `d${k.i++}`
  out.push(`<feMerge result="${r}">${outs.map((o) => `<feMergeNode in="${o}"/>`).join('')}</feMerge>`)
  return r
}

export interface EffectsInput {
  id: string
  /** The drawn shape (fill, outline, lines), turned / flipped — page space. */
  body: string
  /**
   * `body` split into its fill and its line (both turned / flipped), when it
   * has a line: PowerPoint casts the inner shadow from the fill's own
   * silhouette and draws the line over it.
   */
  parts?: { fill: string; line: string }
  /** The silhouette's tight bounds — what shadows / reflections anchor `algn` on: unturned, and turned (page space). */
  bounds?: { own: Box; turned?: Box }
  /** Mirrored about the box centre (before the turn). */
  flipH?: boolean
  flipV?: boolean
  /** The shape's own box (unturned). */
  box: Box
  /** Half the outline's width: PowerPoint anchors shadows / reflections on the drawn edge (measured: a flipped shadow starts 1 pt below a 2 pt outline). */
  edge?: number
  /** The shape's drawn extent (unturned box ∪ path). */
  bbox: Box
  /** Degrees about the box centre. */
  rotation: number
  /** The shape's outline as a clip element (`<path d … transform/>`), for the fill overlay. */
  clip: string
  /**
   * Filter-free glow / shadows (`RenderOpts.effects: 'vector'`): the outline
   * and how it is drawn; the blur becomes stepped masks (`effect-vector.ts`).
   */
  vector?: Omit<VectorSilhouette, 'geoId' | 'clipId'> & { d: string }
}

export interface EffectsResult {
  defs: string[]
  /** The layered markup that replaces the shape. */
  markup: string
  /** Everything drawn, page space. */
  extent: Box
}

const union = (a: Box, b: Box): Box => {
  const x = Math.min(a.x, b.x)
  const y = Math.min(a.y, b.y)
  return { x, y, w: Math.max(a.x + a.w, b.x + b.w) - x, h: Math.max(a.y + a.h, b.y + b.h) - y }
}
const grow = (b: Box, d: number): Box => ({ x: b.x - d, y: b.y - d, w: b.w + 2 * d, h: b.h + 2 * d })
const corners = (b: Box): Pt[] => [
  { x: b.x, y: b.y },
  { x: b.x + b.w, y: b.y },
  { x: b.x + b.w, y: b.y + b.h },
  { x: b.x, y: b.y + b.h },
]
const boxOf = (pts: Pt[]): Box => {
  const xs = pts.map((p) => p.x)
  const ys = pts.map((p) => p.y)
  return { x: Math.min(...xs), y: Math.min(...ys), w: Math.max(...xs) - Math.min(...xs), h: Math.max(...ys) - Math.min(...ys) }
}
const region = (b: Box) => `filterUnits="userSpaceOnUse" x="${n(b.x)}" y="${n(b.y)}" width="${n(b.w)}" height="${n(b.h)}" color-interpolation-filters="sRGB"`

const rot = (deg: number, c: Pt): Affine => {
  const a = (deg * Math.PI) / 180
  const co = Math.cos(a)
  const s = Math.sin(a)
  return [co, s, -s, co, c.x - co * c.x + s * c.y, c.y - s * c.x - co * c.y]
}

/** True when there is anything to draw besides the shape itself. */
export const hasEffects = (fx: ResolvedEffects): boolean =>
  fx.shadows.length > 0 || !!fx.glow || !!fx.softEdge || !!fx.reflection || !!fx.blur || !!fx.fillOverlay || !!fx.dag

export function renderEffects(fx: ResolvedEffects, inp: EffectsInput): EffectsResult {
  const { id, box } = inp
  const e = inp.edge ?? 0
  const anchor = grow(inp.bounds?.own ?? box, e)
  const frames = { own: anchor, ...(inp.bounds?.turned ? { turned: grow(inp.bounds.turned, e) } : {}) }
  const defs: string[] = [`<g id="${id}-shape">${inp.body}</g>`]
  const use = `<use href="#${id}-shape"/>`
  const centre = { x: box.x + box.w / 2, y: box.y + box.h / 2 }
  // the drawn shape's corners in page space
  const R = rot(inp.rotation, centre)
  const bodyPts = corners(inp.bbox).map((p) => applyAffine(R, p))
  const bodyBox = boxOf(bodyPts)
  // vector mode: the outline once (unturned) + its clip, turned and not
  let sil: VectorSilhouette | undefined
  if (inp.vector && !fx.dag) {
    const { d, ...rest } = inp.vector
    sil = { ...rest, geoId: `${id}-geo`, clipId: `${id}-vclip` }
    const rule = rest.fillRule === 'evenodd' ? ' clip-rule="evenodd"' : ''
    defs.push(
      `<path id="${id}-geo" d="${d}"/>`,
      `<clipPath id="${id}-vclip"><use href="#${id}-geo"${rule}/></clipPath>`,
      `<clipPath id="${id}-vclipt"><use href="#${id}-geo"${rule}${rest.turn}/></clipPath>`,
    )
  }
  const half = sil ? sil.strokeWidth / 2 : 0

  // ── effectDag: one graph, the shape itself not drawn ──
  if (fx.dag) {
    const prims: string[] = []
    const out = dagPrims(fx.dag, 'SourceGraphic', { i: 0 }, prims)
    const reach = 3 * dagReach(fx.dag)
    const ext = grow(bodyBox, reach + 2)
    defs.push(`<filter id="${id}-dag" ${region(ext)}>${prims.join('')}<feMerge><feMergeNode in="${out}"/></feMerge></filter>`)
    return { defs, markup: `<g filter="url(#${id}-dag)">${use}</g>`, extent: ext }
  }

  let extent = bodyBox

  // ── the shape, modified ──
  // `wrap` puts the fill overlay + blur around a drawn part (the defs once)
  let wrapOverlay = (s: string) => s
  let wrapBlur = (s: string) => s
  if (fx.fillOverlay) {
    const f = fx.fillOverlay.fill
    let paint: string
    if ('color' in f) paint = `fill="${esc(f.color)}"${f.alpha < 1 ? ` fill-opacity="${n(f.alpha)}"` : ''}`
    else {
      // two stops at 0 / 100 %: PowerPoint's blend (linear light, smoothstep) — as for a shape's own gradient (measured)
      defs.push(
        `<linearGradient id="${id}-ovg" gradientUnits="objectBoundingBox" gradientTransform="rotate(${n(f.angle)} 0.5 0.5)">` +
          officeGradientStops(f.stops).map((s) => `<stop offset="${s.offset}" stop-color="${esc(s.color)}"${s.alpha != null && s.alpha < 1 ? ` stop-opacity="${n(s.alpha)}"` : ''}/>`).join('') +
          `</linearGradient>`,
      )
      paint = `fill="url(#${id}-ovg)"`
    }
    defs.push(`<clipPath id="${id}-ovclip">${inp.clip}</clipPath>`)
    const ov = fx.fillOverlay
    wrapOverlay = (s) =>
      `<g style="isolation:isolate">${s}<g clip-path="url(#${id}-ovclip)" style="mix-blend-mode:${BLEND[ov.blend]}">` +
      `<rect x="${n(inp.bbox.x)}" y="${n(inp.bbox.y)}" width="${n(inp.bbox.w)}" height="${n(inp.bbox.h)}" ${paint}${inp.rotation ? ` transform="rotate(${n(inp.rotation)} ${n(centre.x)} ${n(centre.y)})"` : ''}/></g></g>`
  }
  // shadows and glow come from the shape AFTER `fillOverlay` + `blur` (measured: a
  // blurred shape casts a blurred shadow) but BEFORE the soft edge (a softened
  // shape keeps a full shadow and glow)
  if (fx.blur && fx.blur.stdDev > 0) {
    const ext = grow(bodyBox, 3 * fx.blur.stdDev + 2)
    defs.push(`<filter id="${id}-blur" ${region(ext)}><feGaussianBlur stdDeviation="${n(fx.blur.stdDev)}"/></filter>`)
    if (fx.blur.grow) {
      wrapBlur = (s) => `<g filter="url(#${id}-blur)">${s}</g>`
      extent = union(extent, grow(bodyBox, 3 * fx.blur.stdDev))
    } else {
      // `grow` off: the blur stays inside the shape's box
      defs.push(
        `<clipPath id="${id}-blclip"><rect x="${n(box.x)}" y="${n(box.y)}" width="${n(box.w)}" height="${n(box.h)}"${inp.rotation ? ` transform="rotate(${n(inp.rotation)} ${n(centre.x)} ${n(centre.y)})"` : ''}/></clipPath>`,
      )
      wrapBlur = (s) => `<g clip-path="url(#${id}-blclip)"><g filter="url(#${id}-blur)">${s}</g></g>`
    }
  }
  let shape = wrapBlur(wrapOverlay(use))
  let srcRef = `#${id}-shape`
  if (shape !== use) {
    defs.push(`<g id="${id}-m">${shape}</g>`)
    srcRef = `#${id}-m`
    shape = `<use href="${srcRef}"/>`
  }
  const src = shape

  // the drawn shape: + inner shadow(s), then the soft edge over all of it.
  // The inner shadow's offset is mirrored and turned with the shape (measured:
  // an ellipse at 30° with `dir` 0 darkens the edge at 30°; a triangle with
  // `flipH` the edge at 180°) and it is cast by the fill alone, the line drawn
  // over it (measured: a 2 pt outline stays clean, the shadow's edge is the
  // geometric outline)
  const inner = fx.shadows
    .filter((s) => s.inner)
    .map((s) => {
      const dx = inp.flipH ? -s.dx : s.dx
      const dy = inp.flipV ? -s.dy : s.dy
      const a = (inp.rotation * Math.PI) / 180
      return { ...s, dx: dx * Math.cos(a) - dy * Math.sin(a), dy: dx * Math.sin(a) + dy * Math.cos(a) }
    })
  const split = inner.length > 0 && inp.parts
  // an inner shadow blurs the shape's OUTSIDE: the region must hold its offset + blur
  const innerReach = Math.max(0, ...inner.map((s) => Math.hypot(s.dx, s.dy) + 3 * s.stdDev))
  const modExt = grow(bodyBox, Math.max(3 * (fx.blur?.stdDev ?? 0), innerReach) + 2)
  const mod: string[] = []
  let cur = 'SourceGraphic'
  if (sil) {
    // vector: the blurred outside through a mask, moved against the offset, cut to the fill
    let over = ''
    if (sil.filled)
      inner.forEach((s, i) => {
        const l = vectorEffectLayer({
          id: `${id}-vis${i}`,
          sil,
          region: modExt,
          stdDev: s.stdDev,
          spread: 0,
          withStroke: false,
          invert: true,
          transform: s.dx || s.dy ? `translate(${n(-s.dx)} ${n(-s.dy)})` : '',
          color: s.color,
          alpha: s.alpha,
        })
        defs.push(l.def)
        over += l.markup
      })
    if (over) {
      over = `<g clip-path="url(#${id}-vclipt)">${over}</g>`
      if (split) {
        defs.push(`<g id="${id}-fill">${inp.parts!.fill}</g><g id="${id}-line">${inp.parts!.line}</g>`)
        shape = wrapBlur(wrapOverlay(`<use href="#${id}-fill"/>`)) + over + wrapBlur(`<use href="#${id}-line"/>`)
      } else shape += over
    }
  } else
    inner.forEach((s, i) => {
      mod.push(innerPrims(s, cur, `in${i}`) + `<feMerge result="inm${i}"><feMergeNode in="${cur}"/><feMergeNode in="in${i}"/></feMerge>`)
      cur = `inm${i}`
    })
  if (split && !sil) {
    defs.push(`<g id="${id}-fill">${inp.parts!.fill}</g><g id="${id}-line">${inp.parts!.line}</g>`)
    defs.push(`<filter id="${id}-in" ${region(modExt)}>${mod.join('')}</filter>`)
    shape =
      `<g filter="url(#${id}-in)">${wrapBlur(wrapOverlay(`<use href="#${id}-fill"/>`))}</g>` + wrapBlur(`<use href="#${id}-line"/>`)
    mod.length = 0
    cur = 'SourceGraphic'
  }
  if (fx.softEdge && (fx.softEdge.inset > 0 || fx.softEdge.stdDev > 0)) {
    mod.push(softPrims(fx.softEdge, cur, 'se'))
    cur = 'se'
  }
  if (mod.length) {
    defs.push(`<filter id="${id}-mod" ${region(modExt)}>${mod.join('')}</filter>`)
    shape = `<g filter="url(#${id}-mod)">${shape}</g>`
  }

  // ── glow: under the shape ──
  let glow = ''
  if (fx.glow) {
    const reach = fx.glow.spread + 3 * fx.glow.stdDev
    const ext = grow(bodyBox, reach + 2)
    if (sil) {
      const l = vectorEffectLayer({ id: `${id}-vglow`, sil, region: grow(ext, half), stdDev: fx.glow.stdDev, spread: fx.glow.spread, withStroke: true, invert: false, transform: '', color: fx.glow.color, alpha: fx.glow.alpha })
      defs.push(l.def)
      glow = l.markup
    } else {
      defs.push(`<filter id="${id}-glow" ${region(ext)}>${glowPrims(fx.glow, 'SourceAlpha', 'gl')}</filter>`)
      glow = `<g filter="url(#${id}-glow)">${src}</g>`
    }
    extent = union(extent, grow(bodyBox, reach))
  }
  let comp = glow + shape

  // ── outer / preset shadows: the original silhouette through each matrix ──
  let shadows = ''
  fx.shadows
    .filter((s) => !s.inner)
    .forEach((s, i) => {
      const t = s.transform ?? { sx: 1, sy: 1, kx: 0, ky: 0, algn: 'b' as const }
      const M = effectAffine(anchor, t, s.dx, s.dy, inp.rotation, s.rotWithShape, frames)
      const pts = bodyPts.map((p) => applyAffine(M, p))
      const ext = grow(boxOf(pts), 3 * s.stdDev + 2)
      if (sil) {
        const l = vectorEffectLayer({ id: `${id}-vos${i}`, sil, region: grow(ext, half), stdDev: s.stdDev, spread: 0, withStroke: true, invert: false, transform: mat(M), color: s.color, alpha: s.alpha })
        defs.push(l.def)
        shadows += l.markup
        extent = union(extent, grow(boxOf(pts), 3 * s.stdDev))
        return
      }
      defs.push(
        `<filter id="${id}-sh${i}" ${region(ext)}>` +
          `<feFlood flood-color="${esc(s.color)}" flood-opacity="${n(s.alpha)}" result="f"/><feComposite in="f" in2="SourceAlpha" operator="in" result="c"/>` +
          (s.stdDev > 0 ? `<feGaussianBlur in="c" stdDeviation="${n(s.stdDev)}"/>` : '') +
          `</filter>`,
      )
      shadows += `<g filter="url(#${id}-sh${i})"><use href="${srcRef}" transform="${mat(M)}"/></g>`
      extent = union(extent, grow(boxOf(pts), 3 * s.stdDev))
    })

  // ── reflection: (glow + shape) mirrored, blurred, faded ──
  let reflection = ''
  if (fx.reflection) {
    const r = fx.reflection
    defs.push(`<g id="${id}-comp">${comp}</g>`)
    comp = `<use href="#${id}-comp"/>`
    const M = effectAffine(anchor, r.transform, r.dx, r.dy, inp.rotation, r.rotWithShape, frames)
    // the fade runs over the reflected shape box along `fadeDir` (turned with the shape when rotWithShape)
    const quad = corners(anchor).map((p) => applyAffine(M, applyAffine(R, p)))
    const a = (((r.fadeDir + (r.rotWithShape ? inp.rotation : 0)) % 360) * Math.PI) / 180
    const f = { x: Math.cos(a), y: Math.sin(a) }
    const proj = quad.map((p) => p.x * f.x + p.y * f.y)
    const t0 = Math.min(...proj)
    const t1 = Math.max(...proj)
    const at = (u: number) => t0 + (t1 - t0) * u
    const s0 = at(r.startPos)
    const s1 = at(r.endPos === r.startPos ? r.startPos + 1e-6 : r.endPos)
    const reach = 3 * r.stdDev + (fx.glow ? fx.glow.spread + 3 * fx.glow.stdDev : 0)
    const rbox = grow(boxOf(bodyPts.map((p) => applyAffine(M, p))), reach + 2)
    defs.push(
      `<linearGradient id="${id}-rfg" gradientUnits="userSpaceOnUse" x1="${n(f.x * s0)}" y1="${n(f.y * s0)}" x2="${n(f.x * s1)}" y2="${n(f.y * s1)}">` +
        `<stop offset="0" stop-color="#FFFFFF" stop-opacity="${n(r.startAlpha)}"/><stop offset="1" stop-color="#FFFFFF" stop-opacity="${n(r.endAlpha)}"/></linearGradient>` +
        `<mask id="${id}-rfm" maskUnits="userSpaceOnUse" x="${n(rbox.x)}" y="${n(rbox.y)}" width="${n(rbox.w)}" height="${n(rbox.h)}">` +
        `<rect x="${n(rbox.x)}" y="${n(rbox.y)}" width="${n(rbox.w)}" height="${n(rbox.h)}" fill="url(#${id}-rfg)"/></mask>`,
    )
    let refl = `<use href="#${id}-comp" transform="${mat(M)}"/>`
    if (r.stdDev > 0) {
      defs.push(`<filter id="${id}-rfb" ${region(rbox)}><feGaussianBlur stdDeviation="${n(r.stdDev)}"/></filter>`)
      refl = `<g filter="url(#${id}-rfb)">${refl}</g>`
    }
    reflection = `<g mask="url(#${id}-rfm)">${refl}</g>`
    extent = union(extent, grow(rbox, -2))
  }

  return { defs, markup: reflection + shadows + comp, extent }
}

/** How far (σ-ish, pt) a dag's effects reach past the shape — for its filter region. */
function dagReach(d: ResolvedDag): number {
  let r = 0
  for (const node of d.nodes) {
    if (node.kind === 'shadow') r = Math.max(r, node.shadow.stdDev + Math.hypot(node.shadow.dx, node.shadow.dy) / 3)
    else if (node.kind === 'glow') r = Math.max(r, node.glow.spread / 3 + node.glow.stdDev)
    else if (node.kind === 'blur') r = Math.max(r, node.blur.stdDev)
    else if (node.kind === 'dag') r = Math.max(r, dagReach(node.dag))
  }
  return d.type === 'tree' ? d.nodes.reduce((s, x) => s + (x.kind === 'dag' ? dagReach(x.dag) : 0), r) : r
}

/**
 * Legacy single-filter form (glow + plain outer / inner shadows on one
 * element), kept for callers that only need a `filter=` attribute.
 */
export function buildFilter(fx: ResolvedEffects, bbox: Box, idBase: string): FilterResult | null {
  const prims: string[] = []
  let pad = 0
  if (fx.glow) {
    prims.push(glowPrims(fx.glow, 'SourceAlpha', 'glow') + `<feMerge><feMergeNode in="glow"/><feMergeNode in="SourceGraphic"/></feMerge>`)
    pad = Math.max(pad, fx.glow.spread + 3 * fx.glow.stdDev)
  }
  fx.shadows.forEach((s, i) => {
    if (s.inner) {
      prims.push(`<feMerge result="is${i}p"><feMergeNode/></feMerge>` + innerPrims(s, 'SourceGraphic', `is${i}`) + `<feMerge><feMergeNode in="is${i}p"/><feMergeNode in="is${i}"/></feMerge>`)
    } else {
      prims.push(`<feDropShadow dx="${n(s.dx)}" dy="${n(s.dy)}" stdDeviation="${n(s.stdDev)}" flood-color="${esc(s.color)}" flood-opacity="${n(s.alpha)}"/>`)
    }
    pad = Math.max(pad, Math.hypot(s.dx, s.dy) + 3 * s.stdDev)
  })
  if (prims.length === 0) return null
  const id = `${idBase}-fx`
  const p = Math.ceil(pad) + 2
  return { id, markup: `<filter id="${id}" ${region(grow(bbox, p))}>${prims.join('')}</filter>`, pad: p }
}
