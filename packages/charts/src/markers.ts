/**
 * markers.ts — Office's automatic marker symbol per series: diamond, square,
 * triangle, x, star, circle, plus, then round again (PowerPoint 16.93,
 * `cases/line/line-markers/reference.png` + the `labels` probes).
 */
export type MarkerSymbol = 'circle' | 'square' | 'diamond' | 'triangle' | 'x' | 'plus' | 'star' | 'dash' | 'dot' | 'none'

export const AUTO_MARKERS: MarkerSymbol[] = ['diamond', 'square', 'triangle', 'x', 'star', 'circle', 'plus']

export const autoMarker = (i: number): MarkerSymbol => AUTO_MARKERS[i % AUTO_MARKERS.length]
