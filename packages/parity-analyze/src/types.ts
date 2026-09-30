/** RGBA byte buffer + dimensions, the shared canvas representation. */
export interface Canvas {
  w: number
  h: number
  data: Uint8Array | Buffer
}

/** Pixel region in canvas coordinates. */
export interface Box {
  x: number
  y: number
  w: number
  h: number
}

export type PairState = 'paired' | 'unpaired' | 'ambiguous' | 'misattributed'

/** element↔reference-blob attribution */
export interface PairInfo {
  blobId: number
  state: PairState
  iou: number
  blobColor: [number, number, number]
}

/** region structural comparison (same bbox, two masks) */
export interface StructureMetrics {
  fillIou: number
  areaRatio: number
  chamferMeanPx: number
  hausdorffPx: number
}

/**
 * Verdict for one analysed unit (a whole image, an SVG layer, or a single SVG
 * element). All decisions are derivable from `metrics`/`flags` alone — the diff
 * images are only for human/vision reading.
 */
export interface Verdict {
  id: string
  layer?: string
  role?: string
  kind: 'case' | 'layer' | 'element'
  /** overall pixel match (position + colour), % */
  matchPct: number
  /** position-only overlap of our painted pixels, % */
  shapePct: number
  /** mean colour distance where both sides painted, 0–100 */
  colorDelta: number
  /** differing (changed) pixels inside this verdict's region */
  changedPx: number
  /** share of the whole image's changed pixels in this region, % */
  ofDiffPct: number
  bbox: Box | null
  /** centroid shift of our content vs reference content, px */
  shift: [number, number]
  /** reference has ~no content where we paint → moved / wrong object */
  misplaced: boolean
  /** element↔reference-blob attribution result */
  pairState: PairState
  flags: string[]
  /** pair attribution detail (element verdicts only) */
  pair?: PairInfo
  /** structural metrics over the same bbox (element verdicts only) */
  structure?: StructureMetrics
}
