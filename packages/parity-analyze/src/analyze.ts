/**
 * analyze.ts — element-level SVG-vs-reference analysis orchestration.
 *
 * Per element of our structured SVG: isolate it (everyone else
 * `display="none"`), rasterise at the reference's pixel size, score its own
 * painted pixels against the full reference, pair it with a reference blob
 * (mutual-max on IoU, colour prior), and — for paired elements — run the
 * inverse check (blob alone vs our full render) to catch a good-looking
 * element that is actually covering someone else's object.
 */
import type { Canvas, Verdict, Box, PairState } from './types.js'
import { toMask, count, type Mask } from './mask.js'
import { cropBox } from './png.js'
import { pixelMatch } from './pixel.js'
import { renderSvgToSize, type RenderOpts } from './raster.js'
import { listElements, isolate, elementFill, type SvgElement } from './svg.js'
import { segmentReference, overlapsOf, isolateBlob, type SegmentBlob } from './segment.js'
import { scoreRegion, type RegionScore } from './score.js'
import { analyzeShapeDiff } from './shape-diff.js'

export interface ElementRow {
  el: SvgElement
  verdict: Verdict
  /** isolated full-canvas render of this element at reference pixel size */
  oursCanvas: Canvas
  /** matched region crops (equal size, for looks-same artifacts) */
  regionOurs: Canvas | null
  regionRef: Canvas | null
}

export interface SvgAnalysis {
  refW: number
  refH: number
  totalPx: number
  totalChangedPx: number
  totalMatchPct: number
  blobCount: number
  /** reference objects our render barely covers (< 50 % of their pixels) */
  missingBlobs: { id: number; px: number; coveragePct: number }[]
  elements: ElementRow[]
}

export interface AnalyzeOpts {
  render?: RenderOpts
  maxElements?: number
}

const MIN_PAIR_IOU = 0.2

/** '#rrggbb' → [r,g,b]. */
function hexToRgb(hex: string): [number, number, number] | null {
  const m = hex.replace('#', '').match(/^([0-9a-f]{6})$/i)
  if (!m) return null
  const n = parseInt(m[1], 16)
  return [(n >> 16) & 255, (n >> 8) & 255, n & 255]
}

function colorDist(a: [number, number, number] | null, b: [number, number, number]): number {
  if (!a) return 0
  return Math.abs(a[0] - b[0]) + Math.abs(a[1] - b[1]) + Math.abs(a[2] - b[2])
}

function mkElementList(svg: string): SvgElement[] {
  const els = listElements(svg)
  return els.length > 0 ? els : [{ id: 'svg', role: '', layer: '' }]
}

function makeVerdictBase(el: SvgElement, kind: 'case' | 'layer' | 'element'): Verdict {
  return {
    id: el.id,
    layer: el.layer || undefined,
    role: el.role || undefined,
    kind,
    matchPct: 100,
    shapePct: 100,
    colorDelta: 0,
    changedPx: 0,
    ofDiffPct: 0,
    bbox: null,
    shift: [0, 0],
    misplaced: false,
    pairState: 'unpaired',
    flags: [],
  }
}

interface PairCandidate {
  blob: SegmentBlob
  iou: number
  colorD: number
}

function candidatesOf(
  mask: Mask,
  w: number,
  labels: Int32Array,
  blobs: SegmentBlob[],
  fill: string | null,
): PairCandidate[] {
  const ov = overlapsOf(mask, labels, blobs)
  const fillRgb = fill ? hexToRgb(fill) : null
  const out: PairCandidate[] = []
  for (const b of blobs) {
    const o = ov.get(b.id)!
    if (o.iou < MIN_PAIR_IOU) continue
    out.push({ blob: b, iou: o.iou, colorD: colorDist(fillRgb, b.rgb) })
  }
  // strong shape overlap wins; colour is a soft prior, not a filter
  out.sort((a, b) => b.iou - a.iou || a.colorD - b.colorD)
  return out
}

/** Structural diff over equal-size bbox crops of both canvases. */
function regionStructure(
  ours: Canvas,
  ref: Canvas,
  bb: Box,
): { structure: Verdict['structure']; flags: string[] } | null {
  const o = cropBox(ours, bb)
  const r = cropBox(ref, bb)
  if (o.w < 8 || o.h < 8 || o.w !== r.w || o.h !== r.h) return null
  const d = analyzeShapeDiff(o.data, r.data, o.w, o.h)
  // At ≥ 97 % fill IoU any orientation gain is anti-aliasing noise, not a
  // flipped/rotated element — the probe exists to catch the decent-but-wrong
  // 90–98 % mirror, not sub-pixel edge disagreement.
  const flags =
    d.fill.iou >= 0.97 ? d.flags.filter((f) => !f.startsWith('MIRRORED') && f !== 'ROTATED180') : d.flags
  return {
    structure: {
      fillIou: d.fill.iou,
      areaRatio: d.fill.areaRatio,
      chamferMeanPx: d.contour.chamferMeanPx,
      hausdorffPx: d.contour.hausdorffPx,
    },
    flags,
  }
}



interface RowState {
  el: SvgElement
  verdict: Verdict
  ours: Canvas
  regionOurs: Canvas | null
  regionRef: Canvas | null
  mask: Mask
  cands: PairCandidate[]
  structureFlags: string[]
}

/** Render an element solo at reference size and score its own paint. */
function scoreElementRow(
  el: SvgElement,
  svg: string,
  ref: Canvas,
  labels: Int32Array,
  blobs: SegmentBlob[],
  wholeChanged: number,
  opts: AnalyzeOpts,
): RowState {
  // 'svg' is the synthetic root element when the document has no debug ids
  const isRoot = el.id === 'svg'
  const iso = isRoot ? svg : el.layer ? isolate(svg, { layer: el.layer, id: el.id }) : isolate(svg, { id: el.id })
  const ours = renderSvgToSize(iso, ref.w, ref.h, opts.render)
  const mask = toMask(ours.data, ref.w, ref.h)
  const maskPx = count(mask)
  const verdict = makeVerdictBase(el, isRoot ? 'case' : 'element')

  if (maskPx === 0) {
    return { el, verdict, ours, regionOurs: null, regionRef: null, mask, cands: [], structureFlags: [] }
  }

  const s = scoreRegion(ours, ref)
  const flags: string[] = []
  if (s.misplaced) flags.push('MOVED')
  else if (Math.abs(s.shift[0]) + Math.abs(s.shift[1]) > 3) flags.push(`SHIFTED(${s.shift[0]},${s.shift[1]})`)
  if (s.shapePct > 95 && s.colorDelta >= 12) flags.push(`COLOR(${s.colorDelta.toFixed(1)})`)

  verdict.matchPct = +s.matchPct.toFixed(1)
  verdict.shapePct = +s.shapePct.toFixed(1)
  verdict.colorDelta = s.colorDelta
  verdict.changedPx = s.changedPx
  verdict.ofDiffPct = +((s.changedPx / wholeChanged) * 100).toFixed(1)
  verdict.bbox = s.bbox
  verdict.shift = s.shift
  verdict.misplaced = s.misplaced
  verdict.flags = flags

  let regionOurs: Canvas | null = null
  let regionRef: Canvas | null = null
  let structureFlags: string[] = []
  if (s.bbox && s.ownPx >= 40) {
    regionOurs = cropBox(ours, s.bbox)
    regionRef = cropBox(ref, s.bbox)
    const st = regionStructure(ours, ref, s.bbox)
    if (st) {
      verdict.structure = st.structure
      structureFlags = st.flags
    }
  }

  const cands = candidatesOf(mask, ref.w, labels, blobs, elementFill(svg, el.id))
  return { el, verdict, ours, regionOurs, regionRef, mask, cands, structureFlags }
}

/**
 * Mutual-max attribution + inverse verification for one element's row.
 * Returns the final pair state, and `misattributed` when our render covers the
 * paired reference blob poorly while the element itself looked fine (it was
 * matching someone else's object).
 */
function finalizeRow(
  row: RowState,
  ref: Canvas,
  labels: Int32Array,
  wholeOurs: Canvas,
  blobTop: Map<number, { elId: string; iou: number }>,
  refIsoCache: Map<number, Canvas>,
): void {
  const v = row.verdict
  const best = row.cands[0]
  let state: PairState = 'unpaired'

  if (best) {
    const b = best.blob
    const top = blobTop.get(b.id)
    state = top && top.elId === row.el.id ? 'paired' : 'ambiguous'
    v.pair = {
      blobId: b.id,
      state,
      iou: +best.iou.toFixed(3),
      blobColor: [Math.round(b.rgb[0]), Math.round(b.rgb[1]), Math.round(b.rgb[2])],
    }
    if (best.colorD > 150 && best.iou >= 0.3) v.flags.push(`COLOR(${best.colorD})`)
    v.pairState = state

    // inverse: does our FULL render cover the paired blob's region?
    let refIso = refIsoCache.get(b.id)
    if (!refIso) {
      refIso = isolateBlob(ref, labels, b.id)
      refIsoCache.set(b.id, refIso)
    }
    const rev = scoreRegion(refIso, wholeOurs)
    const coveredPct = rev.shapePct
    if (state === 'paired' && v.shapePct >= 97 && v.matchPct >= 90 && coveredPct < 80) {
      state = 'misattributed'
      v.pair.state = state
      v.pairState = state
      v.flags.push(`MISATTRIBUTED(cov ${coveredPct.toFixed(0)}%)`)
    }
  } else {
    v.pairState = 'unpaired'
    if (v.bbox && !v.misplaced) v.flags.push('UNPAIRED')
  }

  for (const f of row.structureFlags) if (!v.flags.includes(f)) v.flags.push(f)
}

/**
 * Run the full element-level pipeline: whole-image pixelmatch, per-element
 * isolation scoring, blob attribution, inverse verification.
 */
export function analyzeSvgVsReference(svg: string, ref: Canvas, opts: AnalyzeOpts = {}): SvgAnalysis {
  const maxEl = opts.maxElements ?? 120
  const els = mkElementList(svg).slice(0, maxEl)
  const wholeOurs = renderSvgToSize(svg, ref.w, ref.h, opts.render)
  const total = pixelMatch(wholeOurs, ref)
  const seg = segmentReference(ref)
  const wholeChanged = Math.max(1, total.changedPx)

  const rows: RowState[] = []
  for (const el of els) {
    rows.push(scoreElementRow(el, svg, ref, seg.labels, seg.blobs, wholeChanged, opts))
  }

  // blob → best element (for mutual-max)
  const blobTop = new Map<number, { elId: string; iou: number }>()
  for (const row of rows) {
    const best = row.cands[0]
    if (!best) continue
    const cur = blobTop.get(best.blob.id)
    if (!cur || best.iou > cur.iou) blobTop.set(best.blob.id, { elId: row.el.id, iou: best.iou })
  }

  const refIsoCache = new Map<number, Canvas>()
  for (const row of rows) finalizeRow(row, ref, seg.labels, wholeOurs, blobTop, refIsoCache)

  // reference objects our full render barely covers — the "MISSING" guard:
  // a displaced element that lands on someone else's object still leaves its
  // own reference slot undrawn, so per-element 100 % can never hide a move.
  const missingBlobs = computeMissingBlobs(seg.labels, seg.blobs, wholeOurs)

  const elements: ElementRow[] = rows.map((r) => ({
    el: r.el,
    verdict: r.verdict,
    oursCanvas: r.ours,
    regionOurs: r.regionOurs,
    regionRef: r.regionRef,
  }))

  return {
    refW: ref.w,
    refH: ref.h,
    totalPx: total.totalPx,
    totalChangedPx: total.changedPx,
    totalMatchPct: +total.matchPct.toFixed(1),
    blobCount: seg.count,
    missingBlobs,
    elements,
  }
}

function computeMissingBlobs(labels: Int32Array, blobs: SegmentBlob[], wholeOurs: Canvas): SvgAnalysis['missingBlobs'] {
  const wholeMask = toMask(wholeOurs.data, wholeOurs.w, wholeOurs.h)
  const hits = new Map<number, number>()
  const n = wholeMask.length
  for (let i = 0; i < n; i++) {
    if (!wholeMask[i]) continue
    const l = labels[i]
    if (!l) continue
    hits.set(l, (hits.get(l) ?? 0) + 1)
  }
  const out: SvgAnalysis['missingBlobs'] = []
  for (const b of blobs) {
    const covered = hits.get(b.id) ?? 0
    const coveragePct = b.px === 0 ? 100 : (covered / b.px) * 100
    if (coveragePct < 50 && b.px >= 25) {
      out.push({ id: b.id, px: b.px, coveragePct: +coveragePct.toFixed(1) })
    }
  }
  return out
}

