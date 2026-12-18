/**
 * diff-analyze.ts — per-element diff when a case is below the match target.
 *
 * Algorithm (additive isolation):
 *   pass 1 — for each `<g data-layer>` render it SOLO (all other layers
 *            `display="none"`), take its rendered bbox, pixelmatch that bbox
 *            against the reference → per-layer score.
 *   pass 2 — for every layer scoring < `threshold` (or contributing > 3% of
 *            the total diff), do the same per element (`id="..."`), plus a
 *            centroid shift and a dominant-colour delta.
 *
 * Needs no renderer changes — isolation is a string transform on the debug
 * SVG (`display="none"` on non-target elements), re-rasterised with resvg.
 */
import { Resvg } from '@resvg/resvg-js'
import { PNG } from 'pngjs'
import { FONT_FILES, DEFAULT_FONT_FAMILY } from './fonts.js'

/**
 * Rasterise at an INTEGER zoom ≥ `scale`, then area-average down to the exact
 * `scale` size. resvg has no hinting, so a fractional zoom smears every glyph /
 * hairline edge off the pixel grid (the "blurry" render); supersampling from an
 * integer zoom and box-filtering down matches a hinted renderer far better and
 * keeps the white-mask in `score()` stable.
 */
function raster(svg: string, scale: number): PNG {
  const ss = Math.max(1, Math.ceil(scale - 1e-6))
  const r = new Resvg(svg, {
    background: '#ffffff',
    fitTo: { mode: 'zoom', value: ss },
    font:
      FONT_FILES.length > 0
        ? { fontFiles: FONT_FILES, loadSystemFonts: false, defaultFontFamily: DEFAULT_FONT_FAMILY }
        : { loadSystemFonts: true, defaultFontFamily: 'Arial' },
  })
  const big = PNG.sync.read(r.render().asPng())
  return ss === scale ? big : downscale(big, scale / ss)
}

/** Area-average resample by `f` ∈ (0,1]. Each source pixel is read once. */
function downscale(src: PNG, f: number): PNG {
  const tw = Math.max(1, Math.round(src.width * f))
  const th = Math.max(1, Math.round(src.height * f))
  const out = new PNG({ width: tw, height: th })
  const sx = src.width / tw
  const sy = src.height / th
  for (let y = 0; y < th; y++) {
    const y0 = Math.floor(y * sy)
    const y1 = Math.min(src.height, Math.max(y0 + 1, Math.ceil((y + 1) * sy)))
    for (let x = 0; x < tw; x++) {
      const x0 = Math.floor(x * sx)
      const x1 = Math.min(src.width, Math.max(x0 + 1, Math.ceil((x + 1) * sx)))
      let r = 0
      let g = 0
      let b = 0
      let a = 0
      let n = 0
      for (let yy = y0; yy < y1; yy++)
        for (let xx = x0; xx < x1; xx++) {
          const i = (yy * src.width + xx) * 4
          r += src.data[i]
          g += src.data[i + 1]
          b += src.data[i + 2]
          a += src.data[i + 3]
          n++
        }
      const o = (y * tw + x) * 4
      out.data[o] = Math.round(r / n)
      out.data[o + 1] = Math.round(g / n)
      out.data[o + 2] = Math.round(b / n)
      out.data[o + 3] = Math.round(a / n)
    }
  }
  return out
}

// ── SVG isolation ──────────────────────────────────────────

export function isolate(svg: string, target: { layer?: string; id?: string }): string {
  let out = svg.replace(/<g data-layer="([^"]+)"/g, (m, name: string) =>
    target.layer && name !== target.layer ? `${m} display="none"` : m,
  )
  if (target.id) {
    out = out.replace(
      /<(rect|line|path|polyline|polygon|circle|g)\s([^>]*\bid="([^"]+)"[^>]*?)(\/?)>/g,
      (m, tag: string, attrs: string, id: string, sc: string) =>
        id === target.id ? m : `<${tag} ${attrs} display="none"${sc}>`,
    )
  }
  return out
}

/** List `{ layer, id }` for every id'd element, in document order. */
export function listElements(svg: string): { layer: string; id: string; role: string }[] {
  const out: { layer: string; id: string; role: string }[] = []
  const re =
    /<g data-layer="([^"]+)"|<(?:rect|line|path|polyline|polygon|circle|g)\s[^>]*?\bid="([^"]+)"[^>]*?\bdata-role="([^"]+)"/g
  let layer = ''
  let m: RegExpExecArray | null
  while ((m = re.exec(svg))) {
    if (m[1]) layer = m[1]
    else if (m[2]) out.push({ layer, id: m[2], role: m[3] })
  }
  return out
}

export function listLayers(svg: string): string[] {
  return [...new Set([...svg.matchAll(/<g data-layer="([^"]+)"/g)].map((m) => m[1]))]
}

/**
 * Count value gridlines OURS draws vs a rough count detected in the reference —
 * a fast way to see "wrong major unit" (our 20 % step vs PowerPoint's 10 %),
 * which otherwise only shows up as a low gridline `shape %`.
 */
export function gridCheck(
  debugSvg: string,
  ref: PNG,
): { ours: { h: number; v: number }; refApprox: { h: number; v: number } } {
  const ids = [...debugSvg.matchAll(/id="(gridline-[a-z0-9-]+?)"/g)].map((m) => m[1])
  let h = 0
  let v = 0
  for (const id of new Set(ids)) {
    // a `-2` suffixed set is the cross-direction grid (scatter x / bubble)
    if (/gridline-value(-x|.*-2)$/.test(id)) v++
    else h++
  }
  const { width: W, height: H, data } = ref
  const isInk = (i: number) => {
    const a = data[i + 3]
    if (a < 8) return false
    const mx = Math.max(data[i], data[i + 1], data[i + 2])
    const mn = Math.min(data[i], data[i + 1], data[i + 2])
    return mx < 250 && mx - mn < 24
  }
  const runs = (n: number, m: number, at: (a: number, b: number) => number) => {
    const hit: number[] = []
    for (let a = 0; a < n; a++) {
      let c = 0
      for (let b = 0; b < m; b++) if (isInk(at(a, b))) c++
      if (c > m * 0.55) hit.push(a)
    }
    // collapse adjacent indices into one line
    let lines = 0
    for (let k = 0; k < hit.length; k++) if (k === 0 || hit[k] - hit[k - 1] > 3) lines++
    return lines
  }
  const refH = runs(H, W, (y, x) => (y * W + x) * 4)
  const refV = runs(W, H, (x, y) => (y * W + x) * 4)
  return { ours: { h, v }, refApprox: { h: refH, v: refV } }
}

// ── pixel helpers ──────────────────────────────────────────

interface BBox {
  x: number
  y: number
  w: number
  h: number
}

function contentBBox(p: PNG, pad = 3): BBox | null {
  const { width, height, data } = p
  let minX = width
  let minY = height
  let maxX = -1
  let maxY = -1
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      const i = (y * width + x) * 4
      const a = data[i + 3]
      const white = a < 4 || (data[i] > 250 && data[i + 1] > 250 && data[i + 2] > 250)
      if (white) continue
      if (x < minX) minX = x
      if (x > maxX) maxX = x
      if (y < minY) minY = y
      if (y > maxY) maxY = y
    }
  }
  if (maxX < 0) return null
  return {
    x: Math.max(0, minX - pad),
    y: Math.max(0, minY - pad),
    w: Math.min(width, maxX + pad) - Math.max(0, minX - pad),
    h: Math.min(height, maxY + pad) - Math.max(0, minY - pad),
  }
}

function crop(p: PNG, b: BBox): PNG {
  const w = Math.min(b.w, p.width - b.x)
  const h = Math.min(b.h, p.height - b.y)
  const out = new PNG({ width: w, height: h })
  for (let y = 0; y < h; y++) {
    const src = ((b.y + y) * p.width + b.x) * 4
    p.data.copy(out.data, y * w * 4, src, src + w * 4)
  }
  return out
}

function centroid(p: PNG): { x: number; y: number } | null {
  let sx = 0
  let sy = 0
  let n = 0
  for (let y = 0; y < p.height; y++)
    for (let x = 0; x < p.width; x++) {
      const i = (y * p.width + x) * 4
      const white = p.data[i + 3] < 8 || (p.data[i] > 246 && p.data[i + 1] > 246 && p.data[i + 2] > 246)
      if (white) continue
      sx += x
      sy += y
      n++
    }
  return n ? { x: sx / n, y: sy / n } : null
}

function dominantColor(p: PNG): [number, number, number] | null {
  let r = 0
  let g = 0
  let b = 0
  let n = 0
  for (let i = 0; i < p.data.length; i += 4) {
    const white = p.data[i + 3] < 8 || (p.data[i] > 246 && p.data[i + 1] > 246 && p.data[i + 2] > 246)
    if (white) continue
    r += p.data[i]
    g += p.data[i + 1]
    b += p.data[i + 2]
    n++
  }
  return n ? [r / n, g / n, b / n] : null
}

function score(soloRaster: PNG, ref: PNG): {
  /** overall: pixels we paint that also match the ref in RGB (position + colour) */
  score: number
  /** POSITION only: pixels we paint where the ref also painted *something* (colour-blind) */
  shapeScore: number
  /** COLOUR only: mean RGB distance (0–100) over pixels where both painted */
  colorDelta: number
  /** differing pixels inside the mask */
  changed: number
  bbox: BBox
  shift: [number, number]
  /** the reference has ~no content where this element renders → wrong place */
  misplaced: boolean
} | null {
  const bb = contentBBox(soloRaster)
  if (!bb || bb.w < 1 || bb.h < 1) return null
  const oursC = crop(soloRaster, bb)
  const refC = crop(ref, bb)
  const w = Math.min(oursC.width, refC.width)
  const h = Math.min(oursC.height, refC.height)
  if (w < 1 || h < 1) return null

  // Compare ONLY the pixels this element actually paints (its mask in the solo
  // render). Split the miss into POSITION (ref painted anything here?) vs COLOUR
  // (how far off the RGB is where both painted) so a right-place/wrong-colour
  // element reads as `shape 95% · ΔE 40`, not `match 5%`.
  // stricter blank test — only near-pure white is "not painted", so faint
  // hairlines / AA fringes stay in the mask and count against us.
  const isWhite = (d: Uint8Array | Buffer, i: number) =>
    d[i + 3] < 4 || (d[i] > 250 && d[i + 1] > 250 && d[i + 2] > 250)
  let mask = 0
  let rgbMatch = 0
  let shapeHit = 0
  let colSum = 0
  for (let y = 0; y < h; y++) {
    for (let x = 0; x < w; x++) {
      const io = (y * oursC.width + x) * 4
      if (isWhite(oursC.data, io)) continue
      mask++
      const ir = (y * refC.width + x) * 4
      if (isWhite(refC.data, ir)) continue
      shapeHit++
      const d =
        Math.abs(oursC.data[io] - refC.data[ir]) +
        Math.abs(oursC.data[io + 1] - refC.data[ir + 1]) +
        Math.abs(oursC.data[io + 2] - refC.data[ir + 2])
      colSum += d
      if (d <= 45) rgbMatch++ // ~15/channel — strict
    }
  }
  if (mask === 0) return null

  const co = centroid(oursC)
  const cr = centroid(refC)
  const misplaced = !!co && !cr
  const shift: [number, number] = co && cr ? [Math.round(co.x - cr.x), Math.round(co.y - cr.y)] : [0, 0]
  return {
    score: rgbMatch / mask,
    shapeScore: shapeHit / mask,
    colorDelta: shapeHit ? Math.round((colSum / shapeHit / 7.65) * 10) / 10 : 0,
    changed: mask - rgbMatch,
    bbox: bb,
    shift,
    misplaced,
  }
}


// ── the analyzer ───────────────────────────────────────────

export interface RegionRow {
  kind: 'layer' | 'element'
  id: string
  layer?: string
  role?: string
  /** overall match (position + colour), % */
  scorePct: number
  /** POSITION-only match (colour-blind mask overlap), % */
  shapePct: number
  /** differing pixels inside this region's bbox */
  changedPx: number
  /** share of the whole image's differing pixels that fall in this bbox, % (regions overlap → can exceed 100 across rows) */
  ofDiffPct: number
  bbox: BBox
  shift: [number, number]
  colorDelta: number
  misplaced?: boolean
}

export interface AnalyzeResult {
  totalMatchPct: number
  totalChangedPx: number
  layers: RegionRow[]
  elements: RegionRow[]
  markdown: string
}

export function analyzeDiff(
  debugSvg: string,
  refCropPng: Buffer,
  scale: number,
  opts: {
    totalMatchPct: number
    /** total differing pixels of the full image (for the `%ofDiff` column). */
    totalChangedPx?: number
    layerThreshold?: number
    maxElements?: number
  } = { totalMatchPct: 0 },
): AnalyzeResult {
  const ref = PNG.sync.read(refCropPng)
  const thr = opts.layerThreshold ?? 0.99
  const maxEl = opts.maxElements ?? 60
  const total = opts.totalChangedPx && opts.totalChangedPx > 0 ? opts.totalChangedPx : 1

  const layers: RegionRow[] = []
  for (const L of listLayers(debugSvg)) {
    const s = score(raster(isolate(debugSvg, { layer: L }), scale), ref)
    if (s)
      layers.push({
        kind: 'layer',
        id: L,
        scorePct: s.score * 100,
        shapePct: s.shapeScore * 100,
        changedPx: s.changed,
        ofDiffPct: (s.changed / total) * 100,
        bbox: s.bbox,
        shift: s.shift,
        colorDelta: s.colorDelta,
        misplaced: s.misplaced,
      })
  }
  // most impactful first: biggest share of the total diff
  layers.sort((a, b) => b.ofDiffPct - a.ofDiffPct)

  const badLayers = new Set(
    layers.filter((l) => l.scorePct < thr * 100 || l.ofDiffPct >= 3).map((l) => l.id),
  )
  const elements: RegionRow[] = []
  const els = listElements(debugSvg).filter((e) => badLayers.has(e.layer))
  for (const e of els.slice(0, maxEl)) {
    const s = score(raster(isolate(debugSvg, { layer: e.layer, id: e.id }), scale), ref)
    if (s)
      elements.push({
        kind: 'element',
        id: e.id,
        layer: e.layer,
        role: e.role,
        scorePct: s.score * 100,
        shapePct: s.shapeScore * 100,
        changedPx: s.changed,
        ofDiffPct: (s.changed / total) * 100,
        bbox: s.bbox,
        shift: s.shift,
        colorDelta: s.colorDelta,
        misplaced: s.misplaced,
      })
  }
  elements.sort((a, b) => b.ofDiffPct - a.ofDiffPct)

  const bb = (r: RegionRow) => `[${r.bbox.x},${r.bbox.y} ${r.bbox.w}x${r.bbox.h}]`
  const row = (r: RegionRow, cols: string[]) =>
    `| ${cols.join(' | ')} | ${r.scorePct.toFixed(0)}% | ${r.shapePct.toFixed(0)}% | ${Math.min(100, r.ofDiffPct).toFixed(1)}% | ` +
    `${r.misplaced ? 'MOVED' : `(${r.shift[0]},${r.shift[1]})`} | ${r.colorDelta.toFixed(0)} | ${bb(r)} |`

  const gc = gridCheck(debugSvg, ref)
  // Only the "reference has MORE lines than us" direction is trustworthy — a
  // filled mark (bar/area) hides gridlines from the pixel scan, so refApprox can
  // undercount but never overcount.
  const gcWarn =
    gc.refApprox.h > gc.ours.h + 1 || gc.refApprox.v > gc.ours.v + 1
      ? '  ⚠ we draw too few gridlines (major unit too large)'
      : ''

  const lines: string[] = []
  lines.push(
    `# parity analysis — total match ${opts.totalMatchPct.toFixed(1)}% (${total} px differ)\n` +
      `\n_match = position+colour (strict, ≤15/chan) · shape = position only (colour-blind) · ` +
      `ΔE = mean colour distance where both drew (0–100) · %ofDiff = share of the whole ` +
      `image's differing pixels in this bbox (regions overlap → rows don't sum to 100; clamped)_\n` +
      `\n_grid lines — ours H=${gc.ours.h} V=${gc.ours.v} · reference ≈ H=${gc.refApprox.h} V=${gc.refApprox.v}${gcWarn}_\n`,
  )
  lines.push(`## layers (by share of total diff)`)
  lines.push(`| layer | match | shape | %ofDiff | shift px | ΔE | bbox |`)
  lines.push(`|---|---|---|---|---|---|---|`)
  for (const l of layers) lines.push(row(l, [l.id]))
  if (elements.length) {
    lines.push(`\n## elements (in impactful / sub-99% layers)`)
    lines.push(`| id | role | match | shape | %ofDiff | shift px | ΔE | bbox |`)
    lines.push(`|---|---|---|---|---|---|---|---|`)
    for (const e of elements.slice(0, 25)) lines.push(row(e, [e.id, e.role ?? '']))
  }

  return {
    totalMatchPct: opts.totalMatchPct,
    totalChangedPx: total,
    layers,
    elements,
    markdown: lines.join('\n') + '\n',
  }
}
