/**
 * pixel.ts — exact pixel-diff primitives: pixelmatch % (colour+position) and
 * looks-same pass/fail + diffBounds + magenta highlight artifact per bbox.
 *
 * `pixelmatch` gives the score (`match %`); `looks-same` gives the boolean,
 * `diffBounds` (where the difference actually is) and the highlight image.
 * Both need same-size inputs.
 */
import pixelmatch from 'pixelmatch'
import { PNG } from 'pngjs'
import type { Canvas } from './types.js'
import { cropTo } from './png.js'

export interface MatchResult {
  changedPx: number
  totalPx: number
  matchPct: number
  /** magenta-on-white diff image (pixelmatch output) */
  diffPng: Buffer
}

/** Exact pixelmatch % over the intersection of two canvases. */
export function pixelMatch(a: Canvas, b: Canvas, threshold = 0.08): MatchResult {
  const w = Math.min(a.w, b.w)
  const h = Math.min(a.h, b.h)
  const out = new PNG({ width: w, height: h })
  const changed = pixelmatch(
    cropTo(a.data, a.w, w, h),
    cropTo(b.data, b.w, w, h),
    out.data,
    w,
    h,
    { threshold, includeAA: false },
  )
  return {
    changedPx: changed,
    totalPx: w * h,
    matchPct: w * h === 0 ? 0 : (1 - changed / (w * h)) * 100,
    diffPng: PNG.sync.write(out),
  }
}

export interface LooksSameOpts {
  tolerance?: number
  strict?: boolean
  ignoreAntialiasing?: boolean
  antialiasingTolerance?: number
}

export interface LooksSameOutcome {
  equal: boolean
  diffBounds: { left: number; top: number; right: number; bottom: number } | null
}

/**
 * looks-same compare over same-size PNG files. Writes the magenta highlight
 * artifact to `diffPath` (best-effort — a compare failure must not break the
 * analysis).
 */
export async function looksSameCompare(
  refPath: string,
  curPath: string,
  diffPath: string,
  opts: LooksSameOpts = {},
): Promise<LooksSameOutcome> {
  const { default: ls } = await import('looks-same')
  const compareOpts = {
    strict: false,
    tolerance: 2,
    ignoreAntialiasing: true,
    antialiasingTolerance: 4,
    ...opts,
  }
  const res = await ls(refPath, curPath, compareOpts)
  await ls
    .createDiff({
      reference: refPath,
      current: curPath,
      diff: diffPath,
      highlightColor: '#ff00ff',
    })
    .catch(() => {})
  return {
    equal: res.equal,
    diffBounds: res.diffBounds ?? null,
  }
}
