/**
 * profile.ts — numeric edge profile of a foreground mask along rows/columns,
 * normalised to the unit box. The output answers "where exactly is the edge at
 * y = 0.02 / 0.25 / 0.5?" for a shape under hand-tuning.
 */
import type { Mask } from './mask.js'
import type { Canvas } from './types.js'
import { toMask } from './mask.js'

export interface ScanInterval {
  /** normalised [start, end) of an ink run */
  from: number
  to: number
}

export interface LineScan {
  /** normalised position of this scanline (0 = top/left, 1 = bottom/right) */
  t: number
  /** ink intervals on this scanline, normalised to [0, 1] */
  runs: ScanInterval[]
  /** fraction of the scanline covered by ink */
  coverage: number
}

export interface EdgeProfile {
  rows: LineScan[]
  cols: LineScan[]
}

function scanLine(
  at: (i: number) => number,
  ink: (i: number) => boolean,
  len: number,
  t: number,
): LineScan {
  const runs: ScanInterval[] = []
  let start = -1
  let covered = 0
  for (let i = 0; i <= len; i++) {
    const inside = i < len && ink(at(i))
    if (inside && start < 0) start = i
    if (!inside && start >= 0) {
      runs.push({ from: start / len, to: i / len })
      covered += i - start
      start = -1
    }
  }
  return { t, runs, coverage: len === 0 ? 0 : covered / len }
}

/** Sample `n` evenly spaced rows and columns of a mask (unit-box coords). */
export function edgeProfile(c: Canvas, n = 40): EdgeProfile {
  const mask = toMask(c.data, c.w, c.h)
  const rows: LineScan[] = []
  const cols: LineScan[] = []
  for (let k = 0; k < n; k++) {
    const t = n <= 1 ? 0 : k / (n - 1)
    const y = Math.min(c.h - 1, Math.round(t * (c.h - 1)))
    const x = Math.min(c.w - 1, Math.round(t * (c.w - 1)))
    rows.push(scanLine((i) => y * c.w + i, (i) => mask[i] === 1, c.w, t))
    cols.push(scanLine((i) => i * c.w + x, (i) => mask[i] === 1, c.h, t))
  }
  return { rows, cols }
}

/** Compact textual dump of the row profile ("y0.02 → [0.31,0.69] ×1.00"). */
export function formatRows(p: EdgeProfile, max = 16): string {
  const step = Math.max(1, Math.floor(p.rows.length / max))
  const L: string[] = []
  for (let i = 0; i < p.rows.length; i += step) {
    const r = p.rows[i]
    const runs = r.runs.map((s) => `[${s.from.toFixed(3)},${s.to.toFixed(3)}]`).join(' ')
    L.push(`y=${r.t.toFixed(3)} cov=${r.coverage.toFixed(2)}${runs ? ` ${runs}` : ''}`)
  }
  return L.join('\n') + '\n'
}
