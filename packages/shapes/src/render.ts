/**
 * render.ts — `ShapeSpec` → a self-contained SVG string.
 *
 * Mirrors `charts`' `renderChartSVG`: geometry from `core`, a `PathCmd[] → d`
 * serialiser shared with `charts`, effects as a `<filter>`. Output is one
 * `<path>` (plus optional gradient / filter defs) sized to the shape and any
 * effect bleed.
 */
import { toD } from 'core/path/to-d.js'
import { pathBBox } from 'core/path/ops.js'
import { svgDashLengths } from 'core/shape/dash.js'
import type { Box } from 'core/geometry/types.js'
import { resolveGeometry } from './geometry.js'
import { buildFilter } from './effect-svg.js'
import { buildVectorEffects } from './effect-vector.js'
import type { Fill, ShapeSpec, Stroke } from './spec.js'

/** Default autoshape fill when a spec omits `fill`. */
export const DEFAULT_FILL = '#CAD8EF'

export interface RenderOpts {
  /** Extra transparent margin around everything, pt. Default 0. */
  padding?: number
  /** Override the emitted `width`/`height` attributes (pt). Default = viewBox size. */
  width?: number
  height?: number
  /** DOM id stem for gradient / filter defs. Default `"s"`. */
  id?: string
  /**
   * How shadows and glow are drawn. `'filter'` (default): SVG `<filter>`s.
   * `'vector'`: no filters — masks of stepped hard outlines
   * (`effect-vector.ts`), for svg-to-pdfkit / PDF and other consumers that
   * drop `<filter>`.
   */
  effects?: 'filter' | 'vector'
}

export interface RenderResult {
  svg: string
  width: number
  height: number
}

function fillAttrs(fill: Fill | null | undefined, idBase: string, defs: string[]): string {
  if (fill === null) return 'fill="none"'
  const f = fill ?? { type: 'solid' as const, color: DEFAULT_FILL }
  if (f.type === 'solid') {
    return `fill="${f.color}"${f.alpha != null && f.alpha < 1 ? ` fill-opacity="${f.alpha}"` : ''}`
  }
  const id = `${idBase}-grad`
  const stops = f.stops
    .map(
      (s) =>
        `<stop offset="${s.offset}" stop-color="${s.color}"${
          s.alpha != null && s.alpha < 1 ? ` stop-opacity="${s.alpha}"` : ''
        }/>`,
    )
    .join('')
  // DrawingML angle: degrees clockwise from +x. gradientTransform rotates the
  // default (left→right) vector about the box centre.
  defs.push(
    `<linearGradient id="${id}" gradientUnits="objectBoundingBox" x1="0" y1="0" x2="1" y2="0" ` +
      `gradientTransform="rotate(${f.angle} 0.5 0.5)">${stops}</linearGradient>`,
  )
  return `fill="url(#${id})"`
}

/** Base solid colour for face shading — the spec's solid fill, else the default. */
function shadeBase(fill: Fill | null | undefined): string {
  return fill && fill.type === 'solid' ? fill.color : DEFAULT_FILL
}

/** DrawingML path-fill modifiers on an `#rgb` / `#rrggbb` colour: `k < 1`
 *  scales the channels (`darken` 0.6, `darkenLess` 0.8); `k > 1` tints toward
 *  white by `k − 1` (`lightenLess` 1.2, `lighten` 1.4) — both measured off a
 *  PowerPoint export. Multiplying for `k > 1` clips and shifts the hue. */
function shade(hex: string, k: number): string {
  let s = hex.replace('#', '')
  if (s.length === 3) s = s[0] + s[0] + s[1] + s[1] + s[2] + s[2]
  if (s.length !== 6) return hex
  const ch = (i: number) => {
    const c = parseInt(s.slice(i, i + 2), 16)
    const v = Math.round(Math.min(255, Math.max(0, k <= 1 ? c * k : c + (255 - c) * (k - 1))))
    return v.toString(16).padStart(2, '0')
  }
  return `#${ch(0)}${ch(2)}${ch(4)}`
}

/**
 * `stroke-dasharray` for a spec stroke: PowerPoint's dash lengths include the
 * caps (SVG adds them), and no entry is ever 0 — svg-to-pdfkit / pdfkit reject
 * a 0-length dash (a round-cap dot). See `core/shape/dash.ts`. '' = solid.
 */
function dashArray(stroke: Stroke): string {
  return svgDashLengths(stroke.dash!, stroke.width ?? 1, stroke.cap).map(numAttr).join(' ')
}

function strokeAttrs(stroke: Stroke | null | undefined): string {
  if (!stroke) return ''
  const parts = [`stroke="${stroke.color}"`, `stroke-width="${stroke.width ?? 1}"`]
  if (stroke.alpha != null && stroke.alpha < 1) parts.push(`stroke-opacity="${stroke.alpha}"`)
  const dash = stroke.dash?.length ? dashArray(stroke) : ''
  if (dash) parts.push(`stroke-dasharray="${dash}"`)
  if (stroke.cap) parts.push(`stroke-linecap="${stroke.cap}"`)
  if (stroke.join) parts.push(`stroke-linejoin="${stroke.join}"`)
  return ' ' + parts.join(' ')
}

const numAttr = (v: number) => String(Math.round(v * 1000) / 1000)

function unionBox(a: Box, b: Box): Box {
  const x = Math.min(a.x, b.x)
  const y = Math.min(a.y, b.y)
  return { x, y, w: Math.max(a.x + a.w, b.x + b.w) - x, h: Math.max(a.y + a.h, b.y + b.h) - y }
}

export function renderShapeSVG(spec: ShapeSpec, opts: RenderOpts = {}): RenderResult {
  const idBase = opts.id ?? 's'
  const geom = resolveGeometry(spec)
  const d = toD(geom.path)

  const shapeBox: Box = { x: 0, y: 0, w: spec.w, h: spec.h }
  const pathBox = pathBBox(geom.path)

  const defs: string[] = []
  const vectorFx = opts.effects === 'vector'
  const filter = vectorFx ? null : buildFilter(geom.effects, unionBox(shapeBox, pathBox), idBase)
  const strokeWidth = spec.stroke && geom.paint?.stroke !== false ? (spec.stroke.width ?? 1) : 0
  const vector = vectorFx
    ? buildVectorEffects(geom.effects, {
        geoId: `${idBase}-geo`,
        fillRule: spec.fillRule === 'evenodd' ? 'evenodd' : 'nonzero',
        filled: spec.fill !== null && geom.paint?.fill !== false,
        strokeWidth,
        box: unionBox(shapeBox, pathBox),
        idBase,
      })
    : null
  const fxPad = filter?.pad ?? vector?.pad ?? 0

  let view = unionBox(shapeBox, pathBox)
  if (fxPad) {
    view = unionBox(view, {
      x: shapeBox.x - fxPad,
      y: shapeBox.y - fxPad,
      w: shapeBox.w + 2 * fxPad,
      h: shapeBox.h + 2 * fxPad,
    })
  }
  const pad = opts.padding ?? 0
  view = { x: view.x - pad, y: view.y - pad, w: view.w + 2 * pad, h: view.h + 2 * pad }

  if (filter) defs.push(filter.markup)
  if (vector) defs.push(`<path id="${idBase}-geo" d="${d}"/>`, vector.defs)
  const fill = fillAttrs(spec.fill, idBase, defs)
  const fillRule = spec.fillRule && spec.fillRule !== 'nonzero' ? ` fill-rule="${spec.fillRule}"` : ''
  const stroke = strokeAttrs(spec.stroke)

  const turned = spec.rotation != null && spec.rotation % 360 !== 0
  const cx = numAttr(spec.w / 2)
  const cy = numAttr(spec.h / 2)
  const flipped = spec.flipH || spec.flipV
  const rot = flipped
    ? ` transform="translate(${cx} ${cy})${turned ? ` rotate(${spec.rotation})` : ''} scale(${spec.flipH ? -1 : 1} ${spec.flipV ? -1 : 1}) translate(-${cx} -${cy})"`
    : turned
      ? ` transform="rotate(${spec.rotation} ${cx} ${cy})"`
      : ''
  const filterAttr = filter ? ` filter="url(#${filter.id})"` : ''

  // face shading (cube / bevel / can): paint each shade region over the base,
  // outlined like the silhouette — PowerPoint strokes the face edges too
  const shadePaths =
    spec.fill === null
      ? ''
      : (geom.shades ?? [])
          .map(
            (s) =>
              `<path d="${toD(s.path)}" fill="${shade(shadeBase(spec.fill), s.k)}"${s.stroke === false ? '' : stroke}/>`,
          )
          .join('')
  // stroke-only detail lines (DrawingML `fill="none"` paths)
  const detailPath = geom.details?.length && stroke ? `<path d="${toD(geom.details)}" fill="none"${stroke}/>` : ''

  const w = opts.width ?? view.w
  const h = opts.height ?? view.h
  const svg =
    `<svg xmlns="http://www.w3.org/2000/svg" ` +
    `viewBox="${numAttr(view.x)} ${numAttr(view.y)} ${numAttr(view.w)} ${numAttr(view.h)}" ` +
    `width="${numAttr(w)}" height="${numAttr(h)}">` +
    (defs.length ? `<defs>${defs.join('')}</defs>` : '') +
    `<g${rot}${filterAttr}>${vector?.under ?? ''}<path d="${d}" ${geom.paint?.fill === false ? 'fill="none"' : fill}${fillRule}${geom.paint?.stroke === false ? '' : stroke}/>${shadePaths}${detailPath}${vector?.over ?? ''}</g>` +
    `</svg>`

  return { svg, width: w, height: h }
}
