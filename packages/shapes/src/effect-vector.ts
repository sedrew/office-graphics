/**
 * effect-vector.ts — `ResolvedEffects` → filter-free SVG (`RenderOpts.effects:
 * 'vector'`), for consumers that ignore `<filter>`: svg-to-pdfkit (PDF), some
 * print RIPs and email clients.
 *
 * Each outer shadow / glow / inner shadow is ONE solid rectangle in the
 * effect colour, shown through a luminance `<mask>` that holds the blurred
 * silhouette as a staircase of grey levels (`core/effect/steps.ts`): every
 * level is the shape's own outline grown (a round-joined stroke) or shrunk
 * (the fill, clipped, minus such a stroke) by that level's offset — exact for
 * any path, no path offsetting. Masks, clip paths and `<use>` are all things
 * svg-to-pdfkit turns into native PDF soft masks.
 *
 * `renderShapeSVG` calls {@link vectorEffectLayer} from `renderEffects`
 * (`effect-svg.ts`) for each glow / outer / inner shadow, so the vector mode
 * keeps that file's geometry — shadow matrices (skew, scale, `algn`,
 * `rotWithShape`), the turned / mirrored inner-shadow offset, the inner shadow
 * cast by the fill alone under the line, the same extent — and only swaps the
 * blur for the staircase. Blur, soft edge, a reflection's blur and
 * `a:effectDag` have no vector form and stay `<filter>`s.
 *
 * {@link buildVectorEffects} is the standalone form (no matrices: plain
 * offsets, the shape's own frame), the twin of `buildFilter`.
 */
import type { Box } from '@office-graphics/core/geometry/types.js'
import type { ResolvedEffects } from '@office-graphics/core/effect/index.js'
import { blurredEdgeSteps, type EdgeSteps } from '@office-graphics/core/effect/steps.js'

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;')
const n = (v: number) => (Object.is(Math.round(v * 1000) / 1000, -0) ? '0' : String(Math.round(v * 1000) / 1000))
const grey = (v: number) => {
  const c = Math.round(Math.min(1, Math.max(0, v)) * 255).toString(16).padStart(2, '0')
  return `#${c}${c}${c}`
}

export interface VectorEffectsInput {
  /** id of a `<path>` in `<defs>` holding the silhouette, with no paint of its own. */
  geoId: string
  /** Fill rule of that path. */
  fillRule?: 'nonzero' | 'evenodd'
  /** Whether the silhouette includes the path's fill (false: a stroke-only shape). */
  filled: boolean
  /** Stroke width included in the silhouette, pt (0 = unstroked). */
  strokeWidth: number
  /** The shape's box (shape ∪ path bounds), pt. */
  box: Box
  /** DOM id stem. */
  idBase: string
  /** Grey levels per blurred edge. Default `BLUR_STEPS` (16). */
  steps?: number
}

export interface VectorEffectsResult {
  /** `<mask>` / `<clipPath>` defs. */
  defs: string
  /** Markup to paint before the shape (outer shadows, glow). */
  under: string
  /** Markup to paint after the shape (inner shadows). */
  over: string
  /** Outset the viewport needs, pt (as `FilterResult.pad`). */
  pad: number
}

/**
 * The mask body for one blurred silhouette: grey = coverage. Bands are
 * painted widest first so each narrower one overwrites the middle of the
 * last; the inside levels are drawn inside a clip of the fill.
 */
function maskBody(
  st: EdgeSteps,
  inp: Pick<VectorEffectsInput, 'geoId' | 'fillRule' | 'filled'>,
  region: Box | null,
  clipId: string,
  invert: boolean,
): string {
  const g = (k: number) => grey(invert ? 1 - st.levels[k] : st.levels[k])
  const use = (attrs: string) => `<use href="#${inp.geoId}" ${attrs}/>`
  const band = (offset: number, k: number) =>
    use(`fill="none" stroke="${g(k)}" stroke-width="${n(2 * offset)}" stroke-linejoin="round"`)
  let out = ''
  const outer = invert ? 1 - st.levels[0] : st.levels[0]
  if (outer > 0 && region) out += `<rect x="${n(region.x)}" y="${n(region.y)}" width="${n(region.w)}" height="${n(region.h)}" fill="${g(0)}"/>`
  // edges are measured from the geometric outline (the silhouette's own
  // spread — glow, half the stroke — is already in them); a stroke-only
  // shape has no inside: its outline is the centre line
  st.edges.forEach((e, k) => {
    if (e > 0) out += band(e, k + 1)
  })
  if (!inp.filled) return out
  const last = st.levels.length - 1
  out += use(`fill="${g(last)}"${inp.fillRule === 'evenodd' ? ' fill-rule="evenodd"' : ''}`)
  let inside = ''
  for (let k = st.edges.length - 1; k >= 0; k--) {
    const e = st.edges[k]
    if (e < 0) inside += band(-e, k)
  }
  if (inside) out += `<g clip-path="url(#${clipId})">${inside}</g>`
  return out
}

export function buildVectorEffects(fx: ResolvedEffects, inp: VectorEffectsInput): VectorEffectsResult | null {
  const outers = fx.shadows.filter((s) => !s.inner)
  const inners = fx.shadows.filter((s) => s.inner)
  if (!fx.glow && !outers.length && !inners.length) return null

  let pad = 0
  if (fx.glow) pad = Math.max(pad, fx.glow.spread + 3 * fx.glow.stdDev)
  for (const s of fx.shadows) pad = Math.max(pad, Math.hypot(s.dx, s.dy) + 3 * s.stdDev)
  // the same outset as the filter path, so both modes give the same viewport;
  // the masks reach further (a stroke's own shadow is not clipped)
  const p = Math.ceil(pad) + 2
  const half = inp.strokeWidth / 2
  const m = p + Math.ceil(half)
  const region: Box = { x: inp.box.x - m, y: inp.box.y - m, w: inp.box.w + 2 * m, h: inp.box.h + 2 * m }
  const clipId = `${inp.idBase}-vclip`
  const rule = inp.fillRule === 'evenodd' ? ' clip-rule="evenodd"' : ''

  const defs: string[] = [`<clipPath id="${clipId}"><use href="#${inp.geoId}"${rule}/></clipPath>`]
  const paint = (id: string, color: string, alpha: number) =>
    `<rect x="${n(region.x)}" y="${n(region.y)}" width="${n(region.w)}" height="${n(region.h)}" ` +
    `fill="${esc(color)}"${alpha < 1 ? ` fill-opacity="${n(alpha)}"` : ''} mask="url(#${id})"/>`
  const mask = (id: string, body: string, dx: number, dy: number) =>
    `<mask id="${id}" maskUnits="userSpaceOnUse" x="${n(region.x)}" y="${n(region.y)}" ` +
    `width="${n(region.w)}" height="${n(region.h)}">` +
    (dx || dy ? `<g transform="translate(${n(dx)} ${n(dy)})">${body}</g>` : body) +
    `</mask>`
  const steps = (stdDev: number, spread: number) => blurredEdgeSteps(stdDev, spread + half, inp.steps)

  // under the shape, bottom first: outer shadows in reverse (the first one
  // ends up directly under the glow, as feDropShadow chains), then the glow
  let under = ''
  for (let i = outers.length - 1; i >= 0; i--) {
    const s = outers[i]
    const id = `${inp.idBase}-vos${i}`
    defs.push(mask(id, maskBody(steps(s.stdDev, 0), inp, region, clipId, false), s.dx, s.dy))
    under += paint(id, s.color, s.alpha)
  }
  if (fx.glow) {
    const id = `${inp.idBase}-vglow`
    defs.push(mask(id, maskBody(steps(fx.glow.stdDev, fx.glow.spread), inp, region, clipId, false), 0, 0))
    under += paint(id, fx.glow.color, fx.glow.alpha)
  }

  // over the shape: the blurred OUTSIDE (inverted silhouette), moved against
  // the offset — PowerPoint darkens the edge `dir` points to — cut to the shape
  let over = ''
  inners.forEach((s, i) => {
    const id = `${inp.idBase}-vis${i}`
    defs.push(mask(id, maskBody(steps(s.stdDev, 0), inp, region, clipId, true), -s.dx, -s.dy))
    over += paint(id, s.color, s.alpha)
  })
  if (over) over = `<g clip-path="url(#${clipId})">${over}</g>`

  return { defs: defs.join(''), under, over, pad: p }
}

/** The silhouette `renderEffects` blurs in vector mode. */
export interface VectorSilhouette {
  /** id of a `<path>` in `<defs>` holding the outline, unturned, no paint. */
  geoId: string
  fillRule?: 'nonzero' | 'evenodd'
  /** Whether the silhouette includes the fill (false: a stroke-only shape). */
  filled: boolean
  /** Stroke width in the silhouette, pt (0 = unstroked). */
  strokeWidth: number
  /** The shape's own turn / flip, as ` transform="…"` (or ''). */
  turn: string
  /** id of a `<clipPath>` holding the unturned outline (used inside the turn). */
  clipId: string
  /** Grey levels per blurred edge. Default `BLUR_STEPS` (16). */
  steps?: number
}

/**
 * One blurred silhouette, filter-free: a `<mask>` holding the stepped
 * silhouette (turned as drawn, then through `transform` — a shadow's matrix
 * or an inner shadow's offset; page space) and the rect in `color` shown
 * through it over `region` (page space).
 */
export function vectorEffectLayer(o: {
  id: string
  sil: VectorSilhouette
  region: Box
  stdDev: number
  /** Growth before the blur, pt (glow); the stroke's half is added when `withStroke`. */
  spread: number
  withStroke: boolean
  /** Inverted (an inner shadow: the blurred OUTSIDE). */
  invert: boolean
  /** Page-space transform after the shape's own turn (`matrix(…)` / `translate(…)`), or ''. */
  transform: string
  color: string
  alpha: number
}): { def: string; markup: string } {
  const { region: r } = o
  const half = o.withStroke ? o.sil.strokeWidth / 2 : 0
  const st = blurredEdgeSteps(o.stdDev, o.spread + half, o.sil.steps)
  const body = maskBody(st, o.sil, null, o.sil.clipId, o.invert)
  const outer = o.invert ? 1 - st.levels[0] : st.levels[0]
  const box = `x="${n(r.x)}" y="${n(r.y)}" width="${n(r.w)}" height="${n(r.h)}"`
  const def =
    `<mask id="${o.id}" maskUnits="userSpaceOnUse" ${box}>` +
    (outer > 0 ? `<rect ${box} fill="${grey(outer)}"/>` : '') +
    (o.transform ? `<g transform="${o.transform}"><g${o.sil.turn}>${body}</g></g>` : `<g${o.sil.turn}>${body}</g>`) +
    `</mask>`
  const markup = `<rect ${box} fill="${esc(o.color)}"${o.alpha < 1 ? ` fill-opacity="${n(o.alpha)}"` : ''} mask="url(#${o.id})"/>`
  return { def, markup }
}
