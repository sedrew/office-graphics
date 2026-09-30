/**
 * geometry/snap.ts — crisp-line pixel snapping.
 *
 * A 1pt stroke centred on an integer coordinate straddles two device rows and
 * renders blurred in both SVG and canvas. Odd stroke widths want their centre
 * on a half-integer, even widths on an integer. PowerPoint's axis hairlines
 * are crisp — this keeps ours crisp too.
 */
export function crisp(v: number, strokeWidth = 1): number {
  return Math.round(strokeWidth) % 2 === 1 ? Math.round(v) + 0.5 : Math.round(v)
}
