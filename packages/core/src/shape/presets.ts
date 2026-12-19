/**
 * shape/presets.ts — the essential preset-geometry table.
 *
 * A subset of DrawingML `ST_ShapeType`, enough to (a) back `charts`' marks and
 * markers and (b) give `shapes` a useful catalogue. Each builder takes
 * `{ w, h, adj }` (adjust values as 0..1 fractions, PowerPoint semantics) and
 * returns a `PathCmd[]` plus a text rectangle. The full ~187-preset catalogue
 * belongs in `shapes`, layered on top of this.
 *
 * `adj` defaults mirror PowerPoint (`roundRect` → 0.16667·min(w,h), doughnut
 * hole → 0.5, arrow shaft → 0.5, …).
 */
import type { PathCmd, Box, Pt } from '../geometry/types.js'
import { pathBBox } from '../path/ops.js'
import { emitRoundedRectPath, uniformCorners, type CornerSpec, type Corners4 } from './corner.js'
import { annularSector, polar } from './annular.js'
import type { Shape } from './ir.js'
import { shapeToPath } from './render/path.js'
import { evalPresetDef, presetDefDefaults, type EvaluatedPath } from './preset-def.js'
import { PRESET_DEFS } from './preset-defs-data.js'

export interface PresetInput {
  w: number
  h: number
  /** Adjust values, 0..1 (fractions). Missing entries fall back to the preset default. */
  adj?: number[]
  /** Override the corner profile for the rect family (e.g. `{ profile: 'smooth' }`). */
  corner?: Partial<Pick<CornerSpec, 'profile' | 'smoothing' | 'n'>>
}

export interface ResolvedShape {
  /**
   * Declarative geometry — the source of truth. `path` is `shapeToPath(ir)`,
   * kept for renderers that only speak `PathCmd[]`. Render targets that can do
   * better (CSS `border-radius`, exact `polygon()`, canvas `arc()`) switch on
   * `ir.kind` instead of re-deriving structure from `path`.
   */
  ir: Shape
  path: PathCmd[]
  /** Box for a text body, shape-local coordinates. */
  textRect: Box
  width: number
  height: number
  /**
   * Extra regions painted over `path` in a shade of the base fill — the 3-D
   * faces of `cube` / `bevel` / `can`. `k` multiplies the fill lightness
   * (`>1` lighter, `<1` darker). A renderer with no shading can ignore these.
   */
  shades?: { path: PathCmd[]; k: number; stroke?: false }[]
  /**
   * Stroke-only detail drawn over everything (DrawingML `fill="none"` paths):
   * a smiley's mouth, a scroll's curl edges. Never filled.
   */
  details?: PathCmd[]
  /**
   * How `path` itself is painted, when not the default fill + outline:
   * `fill: false` — a stroke-only shape (lines, connectors);
   * `stroke: false` — DrawingML `stroke="false"`: the outline lives in
   * `details` (an `arc`'s wedge is filled but only its curve is stroked).
   */
  paint?: { fill?: false; stroke?: false }
}

/** What a builder returns — `path` always; `ir` optional (`resolvePreset`
 *  wraps a missing one as a `path` node). */
type RawShape = Omit<ResolvedShape, 'ir'> & { ir?: Shape }

export type PresetName =
  | 'rect'
  | 'roundRect'
  | 'round1Rect'
  | 'round2SameRect'
  | 'round2DiagRect'
  | 'snipRect'
  | 'snip2DiagRect'
  | 'snipRoundRect'
  | 'ellipse'
  | 'triangle'
  | 'rtTriangle'
  | 'diamond'
  | 'parallelogram'
  | 'trapezoid'
  | 'pentagon'
  | 'hexagon'
  | 'star4'
  | 'star5'
  | 'star6'
  | 'rightArrow'
  | 'leftArrow'
  | 'upArrow'
  | 'downArrow'
  | 'chevron'
  | 'homePlate'
  | 'plus'
  | 'pie'
  | 'donut'
  | 'blockArc'
  // ── batch 2 ──
  | 'octagon'
  | 'heptagon'
  | 'decagon'
  | 'dodecagon'
  | 'star7'
  | 'star8'
  | 'star10'
  | 'star12'
  | 'star16'
  | 'star24'
  | 'star32'
  | 'plaque'
  | 'snip1Rect'
  | 'frame'
  | 'halfFrame'
  | 'corner'
  | 'diagStripe'
  | 'cube'
  | 'bevel'
  | 'lightningBolt'
  | 'heart'
  | 'sun'
  | 'moon'
  | 'teardrop'
  | 'chord'
  | 'pieWedge'
  | 'mathPlus'
  | 'mathMinus'
  | 'mathMultiply'
  | 'mathEqual'
  | 'mathDivide'
  | 'mathNotEqual'
  // ── batch 3 : flowchart ──
  | 'flowChartProcess'
  | 'flowChartAlternateProcess'
  | 'flowChartDecision'
  | 'flowChartInputOutput'
  | 'flowChartPredefinedProcess'
  | 'flowChartInternalStorage'
  | 'flowChartDocument'
  | 'flowChartMultidocument'
  | 'flowChartTerminator'
  | 'flowChartPreparation'
  | 'flowChartManualInput'
  | 'flowChartManualOperation'
  | 'flowChartConnector'
  | 'flowChartOffpageConnector'
  | 'flowChartPunchedCard'
  | 'flowChartPunchedTape'
  | 'flowChartSummingJunction'
  | 'flowChartOr'
  | 'flowChartCollate'
  | 'flowChartSort'
  | 'flowChartExtract'
  | 'flowChartMerge'
  | 'flowChartOnlineStorage'
  | 'flowChartDelay'
  | 'flowChartMagneticTape'
  | 'flowChartMagneticDisk'
  | 'flowChartMagneticDrum'
  | 'flowChartDisplay'
  // ── batch 3 : block arrows ──
  | 'leftRightArrow'
  | 'upDownArrow'
  | 'quadArrow'
  | 'bentArrow'
  | 'uturnArrow'
  | 'stripedRightArrow'
  | 'notchedRightArrow'
  | 'leftRightArrowCallout'
  | 'rightArrowCallout'
  | 'downArrowCallout'
  // ── batch 3 : basic / misc ──
  | 'can'
  | 'cube2'
  | 'cloud'
  | 'leftBracket'
  | 'rightBracket'
  | 'leftBrace'
  | 'rightBrace'
  | 'bracketPair'
  | 'bracePair'
  | 'foldedCorner'
  | 'smileyFace'
  | 'noSmoking'
  | 'arc2'
  | 'gear6'
  // ── batch 3 : banners ──
  | 'wave'
  | 'doubleWave'
  | 'ribbon'
  | 'ribbon2'
  | 'verticalScroll'
  | 'horizontalScroll'
  | 'irregularSeal1'
  | 'irregularSeal2'
  // ── batch 3 : callouts ──
  | 'wedgeRectCallout'
  | 'wedgeRoundRectCallout'
  | 'wedgeEllipseCallout'
  | 'cloudCallout'
  // ── batch 3 : action buttons ──
  | 'actionButtonBlank'
  | 'actionButtonHome'
  | 'actionButtonForwardNext'
  | 'actionButtonBackPrevious'
  | 'actionButtonInformation'
  // ── batch 4 : remaining block / curved arrows ──
  | 'bentUpArrow'
  | 'leftUpArrow'
  | 'leftRightUpArrow'
  | 'curvedRightArrow'
  | 'curvedLeftArrow'
  | 'curvedUpArrow'
  | 'curvedDownArrow'
  | 'circularArrow'
  // ── batch 4 : remaining callouts ──
  | 'leftArrowCallout'
  | 'upArrowCallout'
  | 'upDownArrowCallout'
  | 'quadArrowCallout'
  // ── batch 4 : basic / flowchart / banner ──
  | 'cornerTabs'
  | 'flowChartOfflineStorage'
  | 'ellipseRibbon'
  | 'ellipseRibbon2'
  | 'chartPlus'
  | 'chartX'
  | 'chartStar'
  // ── batch 4 : action-button glyphs ──
  | 'actionButtonBeginning'
  | 'actionButtonEnd'
  | 'actionButtonReturn'
  | 'actionButtonHelp'
  | 'actionButtonDocument'
  | 'actionButtonSound'
  | 'actionButtonMovie'
  // ── batch 5 : line callouts ──
  | 'callout1'
  | 'callout2'
  | 'callout3'
  | 'borderCallout1'
  | 'borderCallout2'
  | 'borderCallout3'
  | 'accentCallout1'
  | 'accentCallout2'
  | 'accentCallout3'
  | 'accentBorderCallout1'
  | 'accentBorderCallout2'
  | 'accentBorderCallout3'
  // ── batch 6 : remaining spec presets ──
  | 'gear9'
  | 'funnel'
  | 'leftCircularArrow'
  | 'leftRightCircularArrow'
  | 'leftRightRibbon'
  | 'lineInv'
  | 'nonIsoscelesTrapezoid'
  | 'plaqueTabs'
  | 'snip2SameRect'
  | 'squareTabs'
  | 'swooshArrow'
  // lines / connectors (stroke-only) + the open arc
  | 'arc'
  | 'line'
  | 'straightConnector1'
  | 'bentConnector2'
  | 'bentConnector3'
  | 'bentConnector4'
  | 'bentConnector5'
  | 'curvedConnector2'
  | 'curvedConnector3'
  | 'curvedConnector4'
  | 'curvedConnector5'

const poly = (pts: [number, number][], close = true): PathCmd[] => {
  if (pts.length === 0) return []
  const out: PathCmd[] = [['M', pts[0][0], pts[0][1]]]
  for (let i = 1; i < pts.length; i++) out.push(['L', pts[i][0], pts[i][1]])
  if (close) out.push(['Z'])
  return out
}

/** Whole-shape polygon: the `polygon` IR node + its realised `PathCmd[]`. */
const polyR = (w: number, h: number, pts: [number, number][]): { ir: Shape; path: PathCmd[] } => ({
  ir: { kind: 'polygon', w, h, points: pts.map(([x, y]) => ({ x, y })) },
  path: poly(pts),
})

const full = (w: number, h: number): Box => ({ x: 0, y: 0, w, h })
const inset = (w: number, h: number, kx: number, ky = kx): Box => ({
  x: w * kx,
  y: h * ky,
  w: w * (1 - 2 * kx),
  h: h * (1 - 2 * ky),
})
const adjOr = (adj: number[] | undefined, i: number, def: number) =>
  adj && adj[i] != null && Number.isFinite(adj[i]) ? adj[i] : def

const DEG = Math.PI / 180

// action-button glyph facet tones (× the button fill) — measured off a
// PowerPoint export: dark face, mid face, light face.
const AB_DK = 0.6
const AB_MD = 0.8
const AB_LT = 1.4 // `lighten`

// ── rect family ──────────────────────────────────────────

function rectFamily(
  inp: PresetInput,
  radii: [number, number, number, number],
  snip: [boolean, boolean, boolean, boolean] = [false, false, false, false],
): RawShape {
  const { w, h } = inp
  const ss = Math.min(w, h)
  const prof = inp.corner?.profile
  const mk = (i: number): CornerSpec => ({
    profile: snip[i] ? 'snip' : (prof ?? 'arc'),
    radius: radii[i] * ss,
    smoothing: inp.corner?.smoothing,
    n: inp.corner?.n,
  })
  const corners: Corners4 = [mk(0), mk(1), mk(2), mk(3)]
  return {
    ir: { kind: 'rect', w, h, corners },
    path: emitRoundedRectPath(w, h, corners),
    textRect: full(w, h),
    width: w,
    height: h,
  }
}

// ── dispatch ─────────────────────────────────────────────

type Builder = (inp: PresetInput) => RawShape

/** Presets that exist only as an ECMA-376 definition — no hand-written builder. */
const DEF_ONLY = [
  'arc',
  'line',
  'straightConnector1',
  'bentConnector2',
  'bentConnector3',
  'bentConnector4',
  'bentConnector5',
  'curvedConnector2',
  'curvedConnector3',
  'curvedConnector4',
  'curvedConnector5',
] as const satisfies readonly PresetName[]

const HAND_BUILDERS: Record<Exclude<PresetName, (typeof DEF_ONLY)[number]>, Builder> = {
  rect: (i) => ({ path: poly([[0, 0], [i.w, 0], [i.w, i.h], [0, i.h]]), textRect: full(i.w, i.h), width: i.w, height: i.h }),

  roundRect: (i) => {
    const r = adjOr(i.adj, 0, 0.16667)
    return rectFamily(i, [r, r, r, r])
  },

  round1Rect: (i) => {
    const r = adjOr(i.adj, 0, 0.16667)
    return rectFamily(i, [0, r, 0, 0])
  },

  round2SameRect: (i) => {
    const a = adjOr(i.adj, 0, 0.16667)
    const b = adjOr(i.adj, 1, 0)
    return rectFamily(i, [a, a, b, b])
  },

  round2DiagRect: (i) => {
    const a = adjOr(i.adj, 0, 0.16667)
    const b = adjOr(i.adj, 1, 0)
    return rectFamily(i, [a, b, a, b])
  },

  snipRect: (i) => {
    const r = adjOr(i.adj, 0, 0.16667)
    return rectFamily(i, [r, r, r, r], [true, true, true, true])
  },

  snip2DiagRect: (i) => {
    // DrawingML: adj1 = top-left + bottom-right (default 0), adj2 = top-right +
    // bottom-left (default 16667)
    const a = adjOr(i.adj, 0, 0)
    const b = adjOr(i.adj, 1, 0.16667)
    return rectFamily(i, [a, b, a, b], [true, true, true, true])
  },

  snipRoundRect: (i) => {
    // PowerPoint `snipRoundRect`: top-LEFT rounded (adj1), top-RIGHT snipped (adj2).
    const round = adjOr(i.adj, 0, 0.16667)
    const snip = adjOr(i.adj, 1, 0.16667)
    return rectFamily(i, [round, snip, 0, 0], [false, true, false, false])
  },

  ellipse: (i) => {
    const { w, h } = i
    const rx = w / 2
    const ry = h / 2
    return {
      ir: { kind: 'ellipse', w, h },
      path: [
        ['M', 0, ry],
        ['A', rx, ry, 0, 1, 1, w, ry],
        ['A', rx, ry, 0, 1, 1, 0, ry],
        ['Z'],
      ],
      textRect: inset(w, h, 0.146447), // 1 - cos(45°)/... ≈ the inscribed rect
      width: w,
      height: h,
    }
  },

  triangle: (i) => {
    const apex = adjOr(i.adj, 0, 0.5)
    return {
      path: poly([[i.w * apex, 0], [i.w, i.h], [0, i.h]]),
      textRect: { x: i.w * 0.25, y: i.h * 0.5, w: i.w * 0.5, h: i.h * 0.5 },
      width: i.w,
      height: i.h,
    }
  },

  rtTriangle: (i) => ({
    path: poly([[0, 0], [0, i.h], [i.w, i.h]]),
    textRect: { x: i.w * 0.1, y: i.h * 0.5, w: i.w * 0.4, h: i.h * 0.4 },
    width: i.w,
    height: i.h,
  }),

  diamond: (i) => ({
    path: poly([[i.w / 2, 0], [i.w, i.h / 2], [i.w / 2, i.h], [0, i.h / 2]]),
    textRect: inset(i.w, i.h, 0.25),
    width: i.w,
    height: i.h,
  }),

  parallelogram: (i) => {
    // DrawingML: the skew offset is a fraction of the SHORT side (`*/ ss adj`).
    const dx = adjOr(i.adj, 0, 0.25) * Math.min(i.w, i.h)
    return {
      path: poly([[dx, 0], [i.w, 0], [i.w - dx, i.h], [0, i.h]]),
      textRect: { x: dx, y: i.h * 0.1, w: Math.max(0, i.w - 2 * dx), h: i.h * 0.8 },
      width: i.w,
      height: i.h,
    }
  },

  trapezoid: (i) => {
    const dx = adjOr(i.adj, 0, 0.25) * Math.min(i.w, i.h)
    return {
      path: poly([[dx, 0], [i.w - dx, 0], [i.w, i.h], [0, i.h]]),
      textRect: { x: dx, y: i.h * 0.1, w: Math.max(0, i.w - 2 * dx), h: i.h * 0.8 },
      width: i.w,
      height: i.h,
    }
  },

  pentagon: (i) => regularPolygon(i, 5, -Math.PI / 2),

  hexagon: (i) => {
    // DrawingML `hexagon`: flat-top, the angled cut's horizontal inset is
    // `ss·adj` (default 0.25), capped at half the width.
    const kw = Math.min(adjOr(i.adj, 0, 0.25) * Math.min(i.w, i.h), i.w / 2)
    return {
      path: poly([
        [kw, 0],
        [i.w - kw, 0],
        [i.w, i.h / 2],
        [i.w - kw, i.h],
        [kw, i.h],
        [0, i.h / 2],
      ]),
      textRect: inset(i.w, i.h, 0.2),
      width: i.w,
      height: i.h,
    }
  },

  star4: (i) => star(i, 4, adjOr(i.adj, 0, 0.25)),
  star5: (i) => star(i, 5, adjOr(i.adj, 0, 0.38197)),
  star6: (i) => star(i, 6, adjOr(i.adj, 0, 0.57735)),

  rightArrow: (i) => arrow(i, 'right'),
  leftArrow: (i) => arrow(i, 'left'),
  upArrow: (i) => arrow(i, 'up'),
  downArrow: (i) => arrow(i, 'down'),

  chevron: (i) => {
    // notch depth = fraction of the SHORT side (DrawingML `*/ ss adj`)
    const nx = Math.min(adjOr(i.adj, 0, 0.5) * Math.min(i.w, i.h), i.w)
    return {
      path: poly([
        [0, 0],
        [i.w - nx, 0],
        [i.w, i.h / 2],
        [i.w - nx, i.h],
        [0, i.h],
        [nx, i.h / 2],
      ]),
      textRect: { x: nx, y: i.h * 0.25, w: Math.max(0, i.w - 2 * nx), h: i.h * 0.5 },
      width: i.w,
      height: i.h,
    }
  },

  homePlate: (i) => {
    const nx = Math.min(adjOr(i.adj, 0, 0.5) * Math.min(i.w, i.h), i.w)
    return {
      path: poly([[0, 0], [i.w - nx, 0], [i.w, i.h / 2], [i.w - nx, i.h], [0, i.h]]),
      textRect: { x: 0, y: i.h * 0.15, w: i.w - nx, h: i.h * 0.7 },
      width: i.w,
      height: i.h,
    }
  },

  plus: (i) => {
    const k = adjOr(i.adj, 0, 0.25)
    const ax = i.w * k
    const ay = i.h * k
    return {
      path: poly([
        [ax, 0], [i.w - ax, 0], [i.w - ax, ay], [i.w, ay],
        [i.w, i.h - ay], [i.w - ax, i.h - ay], [i.w - ax, i.h], [ax, i.h],
        [ax, i.h - ay], [0, i.h - ay], [0, ay], [ax, ay],
      ]),
      textRect: { x: ax, y: ay, w: i.w - 2 * ax, h: i.h - 2 * ay },
      width: i.w,
      height: i.h,
    }
  },

  pie: (i) => {
    const cx = i.w / 2
    const cy = i.h / 2
    // 0 = 12 o'clock, cw. Default = DrawingML stAng 0° / enAng 270° (+x
    // origin): 3 → 12 o'clock clockwise, the top-right quarter cut out. Always
    // clockwise start → end, like `blockArc`.
    const start = adjOr(i.adj, 0, 90) * DEG
    const TAU = Math.PI * 2
    const sweep = ((adjOr(i.adj, 1, 0) * DEG - start) % TAU + TAU) % TAU || TAU
    const end = start + sweep
    const rO = Math.min(cx, cy)
    if (i.w !== i.h)
      return { path: ellipseSector(i, 'pie', start, sweep), textRect: inset(i.w, i.h, 0.3), width: i.w, height: i.h }
    return {
      ir: { kind: 'arc', w: i.w, h: i.h, cx, cy, rOuter: rO, rInner: 0, startAngle: start, endAngle: end },
      path: annularSector({ cx, cy, rOuter: rO, startAngle: start, endAngle: end }),
      textRect: inset(i.w, i.h, 0.3),
      width: i.w,
      height: i.h,
    }
  },

  donut: (i) => {
    const cx = i.w / 2
    const cy = i.h / 2
    const rO = Math.min(cx, cy)
    const hole = adjOr(i.adj, 0, 0.5)
    if (i.w !== i.h) {
      // hole ratio → DrawingML ring thickness `dr = ss·a`, a = (1 − hole) / 2, pinned to 0..0.5
      const dr = Math.min(Math.max((1 - hole) / 2, 0), 0.5) * Math.min(i.w, i.h)
      return {
        path: ellipseSector(i, 'ring', -Math.PI / 2, Math.PI * 2, dr),
        textRect: inset(i.w, i.h, 0.32),
        width: i.w,
        height: i.h,
      }
    }
    return {
      ir: { kind: 'arc', w: i.w, h: i.h, cx, cy, rOuter: rO, rInner: rO * hole, startAngle: 0, endAngle: Math.PI * 2 },
      path: annularSector({ cx, cy, rOuter: rO, rInner: rO * hole, startAngle: 0, endAngle: Math.PI * 2 }),
      textRect: inset(i.w, i.h, 0.32),
      width: i.w,
      height: i.h,
    }
  },

  blockArc: (i) => {
    const cx = i.w / 2
    const cy = i.h / 2
    const rO = Math.min(cx, cy)
    // DrawingML sweeps stAng → enAng CLOCKWISE, adding a full turn when
    // enAng ≤ stAng — it never takes the short way, so don't let
    // `annularSector` swap the endpoints.
    // angles here are 0 = 12 o'clock, cw; the default (DrawingML stAng 180°,
    // enAng 0°, +x origin) is 9 → 3 o'clock over the top: an upper half-ring.
    const s = adjOr(i.adj, 0, 270) * DEG
    const eRaw = adjOr(i.adj, 1, 90) * DEG
    const TAU = Math.PI * 2
    const sweep = ((eRaw - s) % TAU + TAU) % TAU || TAU
    // adj3 = ring THICKNESS as a fraction of min(w,h), capped at 0.5. Default 0.25.
    const thick = Math.min(adjOr(i.adj, 2, 0.25), 0.5) * Math.min(i.w, i.h)
    const rI = Math.max(0, rO - thick)
    if (i.w !== i.h)
      return { path: ellipseSector(i, 'ring', s, sweep, thick), textRect: inset(i.w, i.h, 0.3), width: i.w, height: i.h }
    return {
      ir: { kind: 'arc', w: i.w, h: i.h, cx, cy, rOuter: rO, rInner: rI, startAngle: s, endAngle: s + sweep },
      path: annularSector({ cx, cy, rOuter: rO, rInner: rI, startAngle: s, endAngle: s + sweep }),
      textRect: inset(i.w, i.h, 0.3),
      width: i.w,
      height: i.h,
    }
  },

  // ── batch 2 : n-gons ───────────────────────────────────

  octagon: (i) => {
    // square with the four corners cut — leg c = adj·ss, adj default
    // 1/(2+√2) ≈ 0.29289 gives a regular octagon in a square.
    const c = adjOr(i.adj, 0, 0.29289) * Math.min(i.w, i.h)
    const { w, h } = i
    return {
      path: poly([
        [c, 0], [w - c, 0], [w, c], [w, h - c],
        [w - c, h], [c, h], [0, h - c], [0, c],
      ]),
      textRect: inset(w, h, 0.15),
      width: w,
      height: h,
    }
  },

  heptagon: (i) => regularPolygon(i, 7, -Math.PI / 2),
  decagon: (i) => regularPolygon(i, 10, -Math.PI / 2 + Math.PI / 10),
  dodecagon: (i) => regularPolygon(i, 12, -Math.PI / 2 + Math.PI / 12),

  // ── batch 2 : stars ───────────────────────────────────

  // star adj = inner / outer radius — twice DrawingML's value (its guide is
  // `wd2·adj/50000`); defaults are PowerPoint's ×2.
  star7: (i) => star(i, 7, adjOr(i.adj, 0, 0.69202)),
  star8: (i) => star(i, 8, adjOr(i.adj, 0, 0.75)),
  star10: (i) => star(i, 10, adjOr(i.adj, 0, 0.85066)),
  star12: (i) => star(i, 12, adjOr(i.adj, 0, 0.75)),
  star16: (i) => star(i, 16, adjOr(i.adj, 0, 0.75)),
  star24: (i) => star(i, 24, adjOr(i.adj, 0, 0.75)),
  star32: (i) => star(i, 32, adjOr(i.adj, 0, 0.75)),

  // ── batch 2 : rect-family ─────────────────────────────

  plaque: (i) =>
    rectFamilyProfile(i, adjOr(i.adj, 0, 0.16667), 'scoop'),

  snip1Rect: (i) => {
    // PowerPoint `snip1Rect`: top-right corner snipped.
    const r = adjOr(i.adj, 0, 0.16667)
    return rectFamily(i, [0, r, 0, 0], [false, true, false, false])
  },

  frame: (i) => {
    const t = adjOr(i.adj, 0, 0.125) * Math.min(i.w, i.h)
    const { w, h } = i
    return {
      path: [
        ...poly([[0, 0], [w, 0], [w, h], [0, h]]), // outer, CW
        ...poly([[t, t], [t, h - t], [w - t, h - t], [w - t, t]]), // inner, CCW → hole
      ],
      textRect: { x: t, y: t, w: w - 2 * t, h: h - 2 * t },
      width: w,
      height: h,
    }
  },

  halfFrame: (i) => {
    // an L — top border + left border (DrawingML `halfFrame`)
    const t1 = adjOr(i.adj, 0, 0.33333) * Math.min(i.w, i.h) // top thickness
    const t2 = adjOr(i.adj, 1, 0.33333) * Math.min(i.w, i.h) // left thickness
    const { w, h } = i
    return {
      path: poly([[0, 0], [w, 0], [w - Math.min(t2, w), t1], [t2, t1], [t2, h - Math.min(t1, h)], [0, h]]),
      textRect: { x: t2, y: t1, w: w - t2, h: h - t1 },
      width: w,
      height: h,
    }
  },

  corner: (i) => {
    // an L filling the bottom-left (DrawingML `corner`)
    const va = adjOr(i.adj, 0, 0.5) * i.w // vertical arm width
    const ha = adjOr(i.adj, 1, 0.5) * i.h // horizontal arm height
    const { w, h } = i
    return {
      path: poly([[0, 0], [va, 0], [va, h - ha], [w, h - ha], [w, h], [0, h]]),
      textRect: { x: 0, y: h - ha, w, h: ha },
      width: w,
      height: h,
    }
  },

  diagStripe: (i) => {
    // a `/` band along the (0,h)→(w,0) anti-diagonal: the outer edge IS that
    // diagonal, the inner edge is parallel and offset toward the origin,
    // crossing both axes at `k` of the box. Clipped to the box → a quad.
    const k = adjOr(i.adj, 0, 0.5)
    const { w, h } = i
    return {
      path: poly([[0, h], [w, 0], [k * w, 0], [0, k * h]]),
      textRect: { x: 0, y: 0, w: k * w, h: k * h },
      width: w,
      height: h,
    }
  },

  // ── batch 2 : "3-D" silhouettes ───────────────────────

  cube: (i) => {
    const d = adjOr(i.adj, 0, 0.25) * Math.min(i.w, i.h)
    const { w, h } = i
    const front = poly([[0, d], [w - d, d], [w - d, h], [0, h]])
    const top = poly([[0, d], [d, 0], [w, 0], [w - d, d]])
    const right = poly([[w - d, d], [w, 0], [w, h - d], [w - d, h]])
    return {
      path: [...front, ...top, ...right], // silhouette (base fill)
      shades: [
        { path: top, k: 1.2 }, // lightenLess
        { path: right, k: 0.8 }, // darkenLess
      ],
      textRect: { x: 0, y: d, w: w - d, h: h - d },
      width: w,
      height: h,
    }
  },

  bevel: (i) => {
    // a solid rectangle with a raised border — four shaded facet trapezoids
    // around a flat inner panel (DrawingML `bevel`).
    const t = adjOr(i.adj, 0, 0.125) * Math.min(i.w, i.h)
    const { w, h } = i
    return {
      path: poly([[0, 0], [w, 0], [w, h], [0, h]]),
      shades: [
        { path: poly([[0, 0], [w, 0], [w - t, t], [t, t]]), k: 1.2 }, // top — lightenLess
        { path: poly([[0, 0], [t, t], [t, h - t], [0, h]]), k: 1.4 }, // left — lighten
        { path: poly([[w, 0], [w, h], [w - t, h - t], [w - t, t]]), k: 0.6 }, // right — darken
        { path: poly([[0, h], [t, h - t], [w - t, h - t], [w, h]]), k: 0.8 }, // bottom — darkenLess
      ],
      textRect: { x: t, y: t, w: w - 2 * t, h: h - 2 * t },
      width: w,
      height: h,
    }
  },

  lightningBolt: (i) => {
    // DrawingML `lightningBolt` outline, normalised to the unit box.
    const N: [number, number][] = [
      [0.0008, 0.1831], [0.3535, 0.3901], [0.2284, 0.4524], [0.5766, 0.6544],
      [0.4676, 0.6911], [1, 1], [0.6774, 0.5968], [0.7653, 0.5564],
      [0.5139, 0.3167], [0.5967, 0.2804], [0.3903, 0],
    ]
    return {
      path: poly(N.map(([x, y]): [number, number] => [x * i.w, y * i.h])),
      textRect: inset(i.w, i.h, 0.3),
      width: i.w,
      height: i.h,
    }
  },

  // ── batch 2 : curved ──────────────────────────────────

  heart: (i) => {
    const { w, h } = i
    const P = (x: number, y: number): [number, number] => [x * w, y * h]
    return {
      path: [
        ['M', ...P(0.5, 1)],
        ['C', ...P(0.3, 0.82), ...P(0, 0.62), ...P(0, 0.36)],
        ['C', ...P(0, 0.12), ...P(0.2, 0), ...P(0.35, 0)],
        ['C', ...P(0.44, 0), ...P(0.5, 0.09), ...P(0.5, 0.24)],
        ['C', ...P(0.5, 0.09), ...P(0.56, 0), ...P(0.65, 0)],
        ['C', ...P(0.8, 0), ...P(1, 0.12), ...P(1, 0.36)],
        ['C', ...P(1, 0.62), ...P(0.7, 0.82), ...P(0.5, 1)],
        ['Z'],
      ] as PathCmd[],
      textRect: inset(w, h, 0.2, 0.25),
      width: w,
      height: h,
    }
  },

  sun: (i) => {
    // a central disc + 8 detached triangular rays (DrawingML `sun`), not a star
    const cx = i.w / 2
    const cy = i.h / 2
    const R = Math.min(i.w, i.h) / 2 // ray tips reach the box
    const rC = R * adjOr(i.adj, 0, 0.5) // disc radius
    const rBase = rC + R * 0.08 // ray base — a gap between disc and rays
    const n = 8
    const hw = (Math.PI / n) * 0.78 // angular half-width of a ray base
    const out: PathCmd[] = [
      ['M', cx - rC, cy],
      ['A', rC, rC, 0, 1, 1, cx + rC, cy],
      ['A', rC, rC, 0, 1, 1, cx - rC, cy],
      ['Z'],
    ]
    for (let k = 0; k < n; k++) {
      const a = (k / n) * Math.PI * 2
      const tip = polar(cx, cy, R, a)
      const b1 = polar(cx, cy, rBase, a - hw)
      const b2 = polar(cx, cy, rBase, a + hw)
      out.push(['M', b1.x, b1.y], ['L', tip.x, tip.y], ['L', b2.x, b2.y], ['Z'])
    }
    return { path: out, textRect: inset(i.w, i.h, 0.32), width: i.w, height: i.h }
  },

  moon: (i) => {
    // DrawingML `moon`: horns at the right corners. In (x/w, y/hd2) space the
    // outer edge is the unit circle centred at the right edge's midpoint, and
    // the inner edge the circle through both horns and (adj, 0) — sagitta
    // 1 − adj, radius (s² + 1) / 2s. `adj` = crescent thickness / w (default 0.5).
    const { w, h } = i
    const a = Math.min(Math.max(adjOr(i.adj, 0, 0.5), 0), 0.875)
    const sag = Math.max(1e-3, 1 - a)
    const R = (sag * sag + 1) / (2 * sag)
    return {
      path: [
        ['M', w, h],
        ['A', w, h / 2, 0, 0, 1, w, 0], // outer: bottom horn → x = 0 → top horn
        ['A', R * w, (R * h) / 2, 0, 0, 0, w, h], // inner: back through (adj·w, h/2)
        ['Z'],
      ] as PathCmd[],
      textRect: { x: 0, y: h * 0.3, w: a * w * 0.7, h: h * 0.4 },
      width: w,
      height: h,
    }
  },

  teardrop: (i) => {
    const R = Math.min(i.w, i.h) / 2
    const cx = i.w / 2
    const cy = i.h / 2
    const k = Math.min(Math.max(adjOr(i.adj, 0, 2), 1), 2) // 1 = round … 2 = point at the corner
    const bx = cx + R * Math.SQRT1_2
    const by = cy - R * Math.SQRT1_2
    const px = bx + (i.w - bx) * (k - 1)
    const py = by + (0 - by) * (k - 1)
    return {
      path: [
        ['M', cx, cy - R],
        ['A', R, R, 0, 1, 0, cx + R, cy], // 3/4 arc through left + bottom
        ['L', px, py],
        ['L', cx, cy - R],
        ['Z'],
      ] as PathCmd[],
      textRect: inset(i.w, i.h, 0.24),
      width: i.w,
      height: i.h,
    }
  },

  // ── batch 2 : arc family ──────────────────────────────

  chord: (i) => {
    const cx = i.w / 2
    const cy = i.h / 2
    const R = Math.min(cx, cy)
    // adj angles use the 12-o'clock / clockwise convention, like `pie` /
    // `blockArc` (the generator converts to DrawingML's +x origin).
    // default = DrawingML 45° → 270° (+x origin)
    const a0 = adjOr(i.adj, 0, 135) * DEG
    const a1 = adjOr(i.adj, 1, 0) * DEG
    const TAU = Math.PI * 2
    const sweep = ((a1 - a0) % TAU + TAU) % TAU || TAU
    if (i.w !== i.h)
      return { path: ellipseSector(i, 'chord', a0, sweep), textRect: inset(i.w, i.h, 0.3), width: i.w, height: i.h }
    const p0 = polar(cx, cy, R, a0)
    const p1 = polar(cx, cy, R, a0 + sweep)
    return {
      path: [
        ['M', p0.x, p0.y],
        ['A', R, R, 0, sweep > Math.PI ? 1 : 0, 1, p1.x, p1.y],
        ['Z'],
      ] as PathCmd[],
      textRect: inset(i.w, i.h, 0.3),
      width: i.w,
      height: i.h,
    }
  },

  pieWedge: (i) => {
    // a quarter circle, right angle at the bottom-right corner (DrawingML `pieWedge`)
    const R = Math.min(i.w, i.h)
    return {
      path: annularSector({ cx: i.w, cy: i.h, rOuter: R, startAngle: -Math.PI / 2, endAngle: 0 }),
      textRect: { x: i.w * 0.45, y: i.h * 0.45, w: i.w * 0.45, h: i.h * 0.45 },
      width: i.w,
      height: i.h,
    }
  },

  // ── batch 2 : math signs ──────────────────────────────
  //
  // adj values mirror DrawingML (`mathPlus/Minus/Multiply/Equal/Divide/NotEqual`),
  // each a fraction of the box unless noted:
  //   plus/minus/multiply  adj1 = stroke thickness           (default 0.2352)
  //   equal                adj1 = bar thickness, adj2 = gap between bars (0.2352 / 0.1176)
  //   divide               adj1 = bar thickness, adj2 = dot radius, adj3 = dot offset from centre
  //   notEqual             adj1 = bar thickness, adj2 = SLASH ANGLE in degrees
  //                        (DrawingML pins it to 70..110, default 110), adj3 = gap between bars

  mathPlus: (i) => {
    const m = 0.09 // small margin off the edges
    const bw = i.w * (1 - 2 * m)
    const bh = i.h * (1 - 2 * m)
    const pts = plusPts(bw, bh, (1 - adjOr(i.adj, 0, 0.2352)) / 2)
    return {
      path: poly(pts.map(([x, y]): [number, number] => [x + i.w * m, y + i.h * m])),
      textRect: inset(i.w, i.h, 0.34),
      width: i.w,
      height: i.h,
    }
  },

  mathMinus: (i) => {
    const k = adjOr(i.adj, 0, 0.2352) / 2 // half bar thickness / h
    const mx = i.w * (0.5 - 0.36745) // DrawingML half-length = w·73490/200000
    const { w, h } = i
    return {
      path: poly([[mx, h * (0.5 - k)], [w - mx, h * (0.5 - k)], [w - mx, h * (0.5 + k)], [mx, h * (0.5 + k)]]),
      textRect: inset(w, h, 0.2, 0.4),
      width: w,
      height: h,
    }
  },

  mathMultiply: (i) => {
    // a saltire: `plus` with thick arms, rotated 45°, scaled to ~0.8 of the box
    const pts = plusPts(i.w, i.h, (1 - adjOr(i.adj, 0, 0.29)) / 2)
    const rs = rotateScale(pts, i.w, i.h, 45) // centred on (w/2, h/2)
    return {
      path: poly(rs.map(([x, y]): [number, number] => [(x - i.w / 2) * 0.72 + i.w / 2, (y - i.h / 2) * 0.72 + i.h / 2])),
      textRect: inset(i.w, i.h, 0.34),
      width: i.w,
      height: i.h,
    }
  },

  mathEqual: (i) => {
    const t = adjOr(i.adj, 0, 0.22) // bar thickness / h
    const g = adjOr(i.adj, 1, 0.12) / 2 // half the gap between bars / h
    const mx = i.w * 0.1 // horizontal margin
    const { w, h } = i
    const y1 = h * (0.5 - g - t)
    const y2 = h * (0.5 - g)
    const y3 = h * (0.5 + g)
    const y4 = h * (0.5 + g + t)
    return {
      path: [
        ...poly([[mx, y1], [w - mx, y1], [w - mx, y2], [mx, y2]]),
        ...poly([[mx, y3], [w - mx, y3], [w - mx, y4], [mx, y4]]),
      ],
      textRect: inset(w, h, 0.2, 0.42),
      width: w,
      height: h,
    }
  },

  mathDivide: (i) => {
    const { w, h } = i
    const t = h * adjOr(i.adj, 0, 0.24) // bar thickness / h
    const dr = h * adjOr(i.adj, 1, 0.11) // dot radius / h
    const off = adjOr(i.adj, 2, 0.28) // dot centre offset from mid / h
    const mx = w * 0.1
    return {
      path: [
        ...poly([[mx, h * 0.5 - t / 2], [w - mx, h * 0.5 - t / 2], [w - mx, h * 0.5 + t / 2], [mx, h * 0.5 + t / 2]]),
        ...circlePath(w / 2, h * (0.5 - off), dr),
        ...circlePath(w / 2, h * (0.5 + off), dr),
      ],
      textRect: inset(w, h, 0.3),
      width: w,
      height: h,
    }
  },

  mathNotEqual: (i) => {
    const { w, h } = i
    const t = h * adjOr(i.adj, 0, 0.2352) // bar thickness / h
    // slash tilt in degrees from the horizontal, measured at the bottom end:
    // 90 = vertical, <90 leans right (`╱`), >90 leans left. DrawingML pins 70..110.
    const angDeg = Math.min(Math.max(adjOr(i.adj, 1, 68), 70 - 8), 110)
    const g = (h * adjOr(i.adj, 2, 0.1176)) / 2 // half the gap between bars / h
    const mx = w * 0.14
    const bars: PathCmd[] = [
      ...poly([[mx, h / 2 - g - t], [w - mx, h / 2 - g - t], [w - mx, h / 2 - g], [mx, h / 2 - g]]),
      ...poly([[mx, h / 2 + g], [w - mx, h / 2 + g], [w - mx, h / 2 + g + t], [mx, h / 2 + g + t]]),
    ]
    // slash: a rotated bar through the centre; +dir points up (screen-y down).
    const ang = (angDeg * Math.PI) / 180
    const dx = Math.cos(ang)
    const dy = -Math.sin(ang)
    const px = -dy // unit perpendicular
    const py = dx
    const half = (h * 0.445) / Math.sin(ang) // vertical reach ≈ half the box each way
    const sw = t * 0.6 // slash half-thickness, tracking the bar weight
    const cx = w / 2
    const cy = h / 2
    const slash: [number, number][] = [
      [cx - dx * half - px * sw, cy - dy * half - py * sw],
      [cx + dx * half - px * sw, cy + dy * half - py * sw],
      [cx + dx * half + px * sw, cy + dy * half + py * sw],
      [cx - dx * half + px * sw, cy - dy * half + py * sw],
    ]
    return {
      path: [...bars, ...poly(slash)],
      textRect: inset(w, h, 0.3),
      width: w,
      height: h,
    }
  },

  // ── flowchart ──────────────────────────────────────────

  flowChartProcess: (i) => rectShape(i),
  flowChartAlternateProcess: (i) => rectFamily(i, [0.14, 0.14, 0.14, 0.14]),
  flowChartDecision: (i) => ({
    path: poly([[i.w / 2, 0], [i.w, i.h / 2], [i.w / 2, i.h], [0, i.h / 2]]),
    textRect: inset(i.w, i.h, 0.25),
    width: i.w,
    height: i.h,
  }),
  flowChartInputOutput: (i) => {
    const dx = i.w * 0.25
    return {
      path: poly([[dx, 0], [i.w, 0], [i.w - dx, i.h], [0, i.h]]),
      textRect: inset(i.w, i.h, 0.25, 0.1),
      width: i.w,
      height: i.h,
    }
  },
  flowChartPredefinedProcess: (i) => {
    const { w, h } = i
    const g = w / 8
    return {
      path: [
        ...poly([[0, 0], [w, 0], [w, h], [0, h]]),
        ['M', g, 0], ['L', g, h],
        ['M', w - g, 0], ['L', w - g, h],
      ],
      textRect: { x: g, y: 0, w: w - 2 * g, h },
      width: w,
      height: h,
    }
  },
  flowChartInternalStorage: (i) => {
    const { w, h } = i
    const g = Math.min(w, h) / 8
    return {
      path: [
        ...poly([[0, 0], [w, 0], [w, h], [0, h]]),
        ['M', g, 0], ['L', g, h],
        ['M', 0, g], ['L', w, g],
      ],
      textRect: { x: g, y: g, w: w - g, h: h - g },
      width: w,
      height: h,
    }
  },
  flowChartDocument: (i) => {
    const { w, h } = i
    const b = h * 0.16
    return {
      path: [
        ['M', 0, 0],
        ['L', w, 0],
        ['L', w, h - b],
        ['C', w * 0.75, h - b * 2.2, w * 0.5, h + b * 0.4, w * 0.25, h - b * 0.6],
        ['C', w * 0.12, h - b * 1.1, 0, h - b * 0.4, 0, h - b],
        ['Z'],
      ] as PathCmd[],
      textRect: { x: 0, y: 0, w, h: h - b * 2 },
      width: w,
      height: h,
    }
  },
  flowChartMultidocument: (i) => {
    const { w, h } = i
    // three stacked sheets; each sheet further back is offset up and to the
    // left, and the front (lowest) sheet carries the wavy bottom edge.
    const s = Math.min(w, h) * 0.085
    const dw = w - 2 * s
    const dh = h - 2 * s
    const doc = (ox: number, oy: number): PathCmd[] => {
      const b = dh * 0.14
      return [
        ['M', ox, oy],
        ['L', ox + dw, oy],
        ['L', ox + dw, oy + dh - b],
        ['C', ox + dw * 0.7, oy + dh - b * 2.4, ox + dw * 0.45, oy + dh + b * 0.4, ox + dw * 0.2, oy + dh - b * 0.6],
        ['C', ox + dw * 0.1, oy + dh - b, ox, oy + dh - b * 0.3, ox, oy + dh - b],
        ['Z'],
      ] as PathCmd[]
    }
    return {
      path: [...doc(0, 2 * s), ...doc(s, s), ...doc(2 * s, 0)],
      textRect: { x: 2 * s, y: 0, w: dw, h: h * 0.55 },
      width: w,
      height: h,
    }
  },
  flowChartTerminator: (i) => rectFamily(i, [0.5, 0.5, 0.5, 0.5]),
  flowChartPreparation: (i) => {
    const kw = i.w * 0.16
    return {
      path: poly([[kw, 0], [i.w - kw, 0], [i.w, i.h / 2], [i.w - kw, i.h], [kw, i.h], [0, i.h / 2]]),
      textRect: inset(i.w, i.h, 0.18),
      width: i.w,
      height: i.h,
    }
  },
  flowChartManualInput: (i) => ({
    path: poly([[0, i.h * 0.22], [i.w, 0], [i.w, i.h], [0, i.h]]),
    textRect: { x: 0, y: i.h * 0.25, w: i.w, h: i.h * 0.7 },
    width: i.w,
    height: i.h,
  }),
  flowChartManualOperation: (i) => {
    const dx = i.w * 0.2
    return {
      path: poly([[0, 0], [i.w, 0], [i.w - dx, i.h], [dx, i.h]]),
      textRect: { x: dx, y: 0, w: i.w - 2 * dx, h: i.h },
      width: i.w,
      height: i.h,
    }
  },
  flowChartConnector: (i) => ellipseShape(i),
  flowChartOffpageConnector: (i) => ({
    path: poly([[0, 0], [i.w, 0], [i.w, i.h * 0.7], [i.w / 2, i.h], [0, i.h * 0.7]]),
    textRect: { x: 0, y: 0, w: i.w, h: i.h * 0.6 },
    width: i.w,
    height: i.h,
  }),
  flowChartPunchedCard: (i) => {
    const c = Math.min(i.w, i.h) * 0.22
    return {
      path: poly([[c, 0], [i.w, 0], [i.w, i.h], [0, i.h], [0, c]]),
      textRect: inset(i.w, i.h, 0.1),
      width: i.w,
      height: i.h,
    }
  },
  flowChartPunchedTape: (i) => {
    // owner's reference path, normalised
    const { w, h } = i
    const P = (x: number, y: number): number[] => [x * w, y * h]
    return {
      path: [
        ['M', ...P(0.002, 0.094)],
        ['C', ...P(0.004, 0.231), ...P(0.509, 0.227), ...P(0.506, 0.08)],
        ['C', ...P(0.507, 0.0), ...P(0.999, -0.02), ...P(0.998, 0.074)],
        ['L', ...P(1.0, 0.9)],
        ['C', ...P(1.0, 0.763), ...P(0.501, 0.777), ...P(0.501, 0.892)],
        ['C', ...P(0.506, 1.02), ...P(0.004, 1.01), ...P(0.0, 0.908)],
        ['Z'],
      ] as PathCmd[],
      textRect: inset(w, h, 0.05, 0.22),
      width: w,
      height: h,
    }
  },
  flowChartSummingJunction: (i) => {
    const { w, h } = i
    const d = Math.min(w, h) / 2
    const c = d - d * Math.SQRT1_2
    return {
      path: [
        ...ellipseShape(i).path,
        ['M', c, c], ['L', w - c, h - c],
        ['M', w - c, c], ['L', c, h - c],
      ],
      textRect: inset(w, h, 0.2),
      width: w,
      height: h,
    }
  },
  flowChartOr: (i) => {
    const { w, h } = i
    return {
      path: [
        ...ellipseShape(i).path,
        ['M', w / 2, 0], ['L', w / 2, h],
        ['M', 0, h / 2], ['L', w, h / 2],
      ],
      textRect: inset(w, h, 0.2),
      width: w,
      height: h,
    }
  },
  flowChartCollate: (i) => ({
    path: poly([[0, 0], [i.w, 0], [0, i.h], [i.w, i.h]]),
    textRect: inset(i.w, i.h, 0.25, 0.3),
    width: i.w,
    height: i.h,
  }),
  flowChartSort: (i) => ({
    path: [
      ...poly([[i.w / 2, 0], [i.w, i.h / 2], [i.w / 2, i.h], [0, i.h / 2]]),
      ['M', 0, i.h / 2], ['L', i.w, i.h / 2],
    ],
    textRect: inset(i.w, i.h, 0.28, 0.35),
    width: i.w,
    height: i.h,
  }),
  flowChartExtract: (i) => ({
    path: poly([[i.w / 2, 0], [i.w, i.h], [0, i.h]]),
    textRect: { x: i.w * 0.25, y: i.h * 0.45, w: i.w * 0.5, h: i.h * 0.5 },
    width: i.w,
    height: i.h,
  }),
  flowChartMerge: (i) => ({
    path: poly([[0, 0], [i.w, 0], [i.w / 2, i.h]]),
    textRect: { x: i.w * 0.25, y: 0, w: i.w * 0.5, h: i.h * 0.5 },
    width: i.w,
    height: i.h,
  }),
  flowChartOnlineStorage: (i) => {
    const { w, h } = i
    const c = w * 0.16
    return {
      path: [
        ['M', c, 0],
        ['L', w - c, 0],
        ['A', c, h / 2, 0, 0, 1, w - c, h], // right cap bulges out to x = w
        ['L', c, h],
        ['A', c, h / 2, 0, 0, 1, c, 0], // left cap — concave (curves into the body)
        ['Z'],
      ] as PathCmd[],
      textRect: { x: c * 2, y: 0, w: w - c * 3, h },
      width: w,
      height: h,
    }
  },
  flowChartDelay: (i) => {
    const { w, h } = i
    return {
      path: [
        ['M', 0, 0],
        ['L', w - h / 2, 0],
        ['A', h / 2, h / 2, 0, 0, 1, w - h / 2, h],
        ['L', 0, h],
        ['Z'],
      ] as PathCmd[],
      textRect: { x: 0, y: 0, w: w - h / 2, h },
      width: w,
      height: h,
    }
  },
  flowChartMagneticTape: (i) => {
    // DrawingML: the full-box ellipse from 6 o'clock clockwise round to the
    // visual angle atan(h/w), then out to the right edge at ib = vc + hd2·sin45°
    // and down to the bottom-right corner.
    const { w, h } = i
    const [xe, ye] = ellAt(w / 2, h / 2, w / 2, h / 2, Math.atan2(h, w))
    const ib = h / 2 + (h / 2) * Math.SQRT1_2
    return {
      path: [
        ['M', w / 2, h],
        ['A', w / 2, h / 2, 0, 1, 1, xe, ye],
        ['L', w, ib],
        ['L', w, h],
        ['Z'],
      ] as PathCmd[],
      textRect: inset(w, h, 0.24),
      width: w,
      height: h,
    }
  },
  flowChartMagneticDisk: (i) => cylinderShape(i, 'v'),
  flowChartMagneticDrum: (i) => cylinderShape(i, 'h'),
  flowChartDisplay: (i) => {
    const { w, h } = i
    const c = w * 0.16
    return {
      path: [
        ['M', 0, h / 2],
        ['L', c, 0],
        ['L', w - c, 0],
        ['A', c, h / 2, 0, 0, 1, w - c, h],
        ['L', c, h],
        ['Z'],
      ] as PathCmd[],
      textRect: { x: c, y: 0, w: w - 2 * c, h },
      width: w,
      height: h,
    }
  },

  // ── block arrows (straight) ────────────────────────────

  leftRightArrow: (i) => {
    const { w, h } = i
    const ss = Math.min(w, h)
    const th = h * adjOr(i.adj, 0, 0.5)
    const head = Math.min(adjOr(i.adj, 1, 0.5) * ss, w * 0.5)
    const t0 = (h - th) / 2
    return {
      path: poly([
        [0, h / 2], [head, 0], [head, t0], [w - head, t0], [w - head, 0], [w, h / 2],
        [w - head, h], [w - head, h - t0], [head, h - t0], [head, h],
      ]),
      textRect: { x: head, y: t0, w: w - 2 * head, h: th },
      width: w,
      height: h,
    }
  },
  upDownArrow: (i) => {
    const g = BUILDERS.leftRightArrow({ ...i, w: i.h, h: i.w })
    return {
      path: g.path.map((c): PathCmd => (c[0] === 'Z' ? c : [c[0], c[2] as number, i.h - (c[1] as number)] as PathCmd)),
      textRect: { x: i.w * 0.3, y: i.h * 0.25, w: i.w * 0.4, h: i.h * 0.5 },
      width: i.w,
      height: i.h,
    }
  },
  quadArrow: (i) => {
    const { w, h } = i
    const s = Math.min(w, h)
    const th = s * adjOr(i.adj, 0, 0.22) / 2
    const head = s * 0.28
    const cx = w / 2
    const cy = h / 2
    return {
      path: poly([
        [cx, 0], [cx + head, head], [cx + th, head], [cx + th, cy - th], [w - head, cy - th], [w - head, cy - head],
        [w, cy], [w - head, cy + head], [w - head, cy + th], [cx + th, cy + th], [cx + th, h - head], [cx + head, h - head],
        [cx, h], [cx - head, h - head], [cx - th, h - head], [cx - th, cy + th], [head, cy + th], [head, cy + head],
        [0, cy], [head, cy - head], [head, cy - th], [cx - th, cy - th], [cx - th, head], [cx - head, head],
      ]),
      textRect: inset(w, h, 0.34),
      width: w,
      height: h,
    }
  },
  bentArrow: (i) => {
    // shaft rises from the bottom-left, bends through a rounded corner, and the
    // horizontal arm ends in an arrowhead pointing right.
    const { w, h } = i
    const ss = Math.min(w, h)
    const t = ss * adjOr(i.adj, 0, 0.25) // limb thickness
    const hl = ss * adjOr(i.adj, 1, 0.25) // arrowhead length
    const oh = ss * adjOr(i.adj, 2, 0.125) // arrowhead overhang each side
    const hH = t / 2 + oh // arrowhead half-height (head centreline y = hH)
    const rO = Math.min(w - hl - t, h - (hH + t / 2)) * Math.min(Math.max(adjOr(i.adj, 3, 0.9), 0), 1)
    const rI = Math.max(0, rO - t)
    const xBack = w - hl
    const armTop = hH - t / 2
    const armBot = hH + t / 2
    const pts: [number, number][] = [
      ...arcPts(rO, armTop + rO, rO, Math.PI, Math.PI * 1.5, 8), // outer corner: left edge → arm top
      [xBack, armTop],
      [xBack, 0],
      [w, hH], // tip
      [xBack, 2 * hH],
      [xBack, armBot],
      ...arcPts(t + rI, armBot + rI, rI, Math.PI * 1.5, Math.PI, 8), // inner corner: arm underside → shaft
      [t, h],
      [0, h],
    ]
    return {
      path: poly(pts),
      textRect: { x: t, y: armBot, w: xBack - t, h: h - armBot },
      width: w,
      height: h,
    }
  },
  uturnArrow: (i) => {
    // up the left limb, round a semicircular bend across the top, back down the
    // right limb to an arrowhead pointing down. Traced off a PowerPoint export:
    // limb 0.25·ss, head overhang 0.125·ss, head 0.25·ss, bend radius 0.4375·h,
    // tip at 0.75·h.
    const { w, h } = i
    const ss = Math.min(w, h)
    const t = ss * adjOr(i.adj, 0, 0.25) // limb thickness
    const oh = ss * adjOr(i.adj, 1, 0.125) // arrowhead overhang each side
    const hl = ss * adjOr(i.adj, 2, 0.25) // arrowhead length
    const rO = Math.max(t, Math.min(h * adjOr(i.adj, 3, 0.4375), (w - oh) / 2)) // outer bend radius
    const rI = Math.max(0, rO - t)
    const tipY = h * adjOr(i.adj, 4, 0.75)
    const baseY = tipY - hl // arrowhead shoulder y
    const shaftL = w - oh - t // right-limb inner x
    const shaftR = w - oh // right-limb outer x
    const cxR = shaftL - rI // right-bend centre x (left bend centred at rO)
    const pointX = (shaftL + shaftR) / 2
    const P = Math.PI
    return {
      path: poly([
        [0, h], [0, rO],
        ...arcPts(rO, rO, rO, P, 1.5 * P, 10), // outer bend: left limb → top
        [cxR, 0],
        ...arcPts(cxR, rO, rO, 1.5 * P, 2 * P, 10), // outer bend: top → right limb
        [shaftR, baseY], [w, baseY], [pointX, tipY], [shaftL - oh, baseY], [shaftL, baseY],
        [shaftL, rO],
        ...arcPts(cxR, rO, rI, 2 * P, 1.5 * P, 10), // inner bend: right limb → top
        [rO, rO - rI],
        ...arcPts(rO, rO, rI, 1.5 * P, P, 10), // inner bend: top → left limb
        [t, h],
      ]),
      textRect: { x: t, y: rO, w: Math.max(0, shaftL - t), h: h - rO },
      width: w,
      height: h,
    }
  },
  stripedRightArrow: (i) => {
    const { w, h } = i
    const ss = Math.min(w, h)
    const th = h * adjOr(i.adj, 0, 0.5)
    const head = adjOr(i.adj, 1, 0.5) * ss
    const t0 = (h - th) / 2
    const s = w * 0.06
    return {
      path: [
        ...poly([[0, t0], [s * 0.6, t0], [s * 0.6, h - t0], [0, h - t0]]),
        ...poly([[s, t0], [s * 1.8, t0], [s * 1.8, h - t0], [s, h - t0]]),
        ...poly([[s * 2.3, t0], [w - head, t0], [w - head, 0], [w, h / 2], [w - head, h], [w - head, h - t0], [s * 2.3, h - t0]]),
      ],
      textRect: { x: s * 3, y: t0, w: w - head - s * 3, h: th },
      width: w,
      height: h,
    }
  },
  notchedRightArrow: (i) => {
    const { w, h } = i
    const ss = Math.min(w, h)
    const th = h * adjOr(i.adj, 0, 0.5)
    const head = adjOr(i.adj, 1, 0.5) * ss
    const t0 = (h - th) / 2
    const n = th * 0.5
    return {
      path: poly([
        [0, t0], [w - head, t0], [w - head, 0], [w, h / 2], [w - head, h], [w - head, h - t0], [0, h - t0], [n, h / 2],
      ]),
      textRect: { x: n, y: t0, w: w - head - n, h: th },
      width: w,
      height: h,
    }
  },
  rightArrowCallout: (i) => {
    // Traced off a PowerPoint export: box 0.65·w, shaft 0.25·ss thick,
    // arrowhead 0.25·ss long × 0.5·ss wide.
    const { w, h } = i
    const ss = Math.min(w, h)
    const bw = w * 0.65 // callout box length
    const th = ss * 0.25 // shaft thickness
    const t0 = (h - th) / 2
    const head = ss * 0.25 // arrowhead length
    const hh = h / 2 - ss * 0.25 // arrowhead shoulder y
    return {
      path: poly([
        [0, 0], [bw, 0], [bw, t0], [w - head, t0], [w - head, hh], [w, h / 2], [w - head, h - hh], [w - head, h - t0], [bw, h - t0], [bw, h], [0, h],
      ]),
      textRect: { x: 0, y: 0, w: bw, h },
      width: w,
      height: h,
    }
  },
  leftRightArrowCallout: (i) => {
    // as `rightArrowCallout`, mirrored: arrowheads both ends, box in the middle.
    const { w, h } = i
    const ss = Math.min(w, h)
    const th = ss * 0.25 // shaft thickness
    const t0 = (h - th) / 2
    const head = ss * 0.25 // arrowhead length
    const hh = h / 2 - ss * 0.25 // arrowhead shoulder y
    const bx = ss * 0.26 // callout box wall (head + a thin lip)
    return {
      path: poly([
        [0, h / 2], [head, hh], [head, t0], [bx, t0], [bx, 0], [w - bx, 0], [w - bx, t0], [w - head, t0], [w - head, hh], [w, h / 2],
        [w - head, h - hh], [w - head, h - t0], [w - bx, h - t0], [w - bx, h], [bx, h], [bx, h - t0], [head, h - t0], [head, h - hh],
      ]),
      textRect: { x: bx, y: t0, w: w - 2 * bx, h: th },
      width: w,
      height: h,
    }
  },
  downArrowCallout: (i) => {
    const g = BUILDERS.rightArrowCallout({ ...i, w: i.h, h: i.w })
    return {
      path: g.path.map((c): PathCmd => (c[0] === 'Z' ? c : [c[0], i.w - (c[2] as number), c[1] as number] as PathCmd)),
      textRect: { x: 0, y: 0, w: i.w, h: i.h * 0.55 },
      width: i.w,
      height: i.h,
    }
  },

  // ── basic / misc ───────────────────────────────────────

  can: (i) => cylinderShape(i, 'v'),
  cube2: (i) => BUILDERS.cube(i),
  cloud: (i) => {
    const { w, h } = i
    // lobe apexes on a near-edge ring; the arc between consecutive apexes
    // bulges outward, so the union fills most of the box (≈0.75).
    const ring: [number, number][] = ([
      [0.35, 0.07], [0.53, 0.04], [0.71, 0.07], [0.86, 0.18],
      [0.94, 0.36], [0.93, 0.55], [0.86, 0.73], [0.71, 0.86],
      [0.52, 0.92], [0.32, 0.88], [0.17, 0.76], [0.08, 0.58],
      [0.06, 0.38], [0.12, 0.2], [0.23, 0.09],
    ] as [number, number][]).map(([x, y]): [number, number] => [x * w, y * h])
    const b: PathCmd[] = [['M', ring[0][0], ring[0][1]]]
    for (let k = 1; k <= ring.length; k++) {
      const [px, py] = ring[k - 1]
      const [x, y] = ring[k % ring.length]
      const r = Math.hypot(x - px, y - py) * 0.72
      b.push(['A', r, r, 0, 0, 1, x, y])
    }
    b.push(['Z'])
    return { path: b, textRect: inset(w, h, 0.22), width: w, height: h }
  },
  leftBracket: (i) => ({ path: bracketPath(i.w, i.h, false, adjOr(i.adj, 0, 0.08333)), textRect: inset(i.w, i.h, 0.2, 0.12), width: i.w, height: i.h }),
  rightBracket: (i) => ({ path: bracketPath(i.w, i.h, true, adjOr(i.adj, 0, 0.08333)), textRect: inset(i.w, i.h, 0.2, 0.12), width: i.w, height: i.h }),
  leftBrace: (i) => ({ path: bracePath(i.w, i.h, false, adjOr(i.adj, 0, 0.08333), adjOr(i.adj, 1, 0.5)), textRect: { x: i.w * 0.5, y: 0, w: i.w * 0.45, h: i.h }, width: i.w, height: i.h }),
  rightBrace: (i) => ({ path: bracePath(i.w, i.h, true, adjOr(i.adj, 0, 0.08333), adjOr(i.adj, 1, 0.5)), textRect: { x: i.w * 0.05, y: 0, w: i.w * 0.45, h: i.h }, width: i.w, height: i.h }),
  bracketPair: (i) => {
    const r = Math.min(adjOr(i.adj, 0, 0.16667), 0.5) * Math.min(i.w, i.h)
    return {
      path: emitRoundedRectPath(i.w, i.h, uniformCorners({ profile: 'arc', radius: r })),
      textRect: inset(i.w, i.h, 0.16, 0.05),
      width: i.w,
      height: i.h,
    }
  },
  bracePair: (i) => {
    // rounded-rect frame inset by the pinch depth, + a pinch poking out each side at mid-height
    const { w, h } = i
    const cr = Math.min(adjOr(i.adj, 0, 0.08333) * Math.min(w, h), h * 0.28)
    const d = Math.min(Math.max(w * 0.065, cr), w * 0.2) // frame inset from the box edge (pinch fills it)
    const yp = Math.min(Math.max(h * adjOr(i.adj, 1, 0.5), cr * 2), h - cr * 2)
    const xr = w - d
    const pts: [number, number][] = [
      [d + cr, 0],
      [xr - cr, 0],
      ...arcPts(xr - cr, cr, cr, -Math.PI / 2, 0, 5),
      [xr, yp - cr],
      [w, yp], // right pinch tip
      [xr, yp + cr],
      [xr, h - cr],
      ...arcPts(xr - cr, h - cr, cr, 0, Math.PI / 2, 5),
      [d + cr, h],
      ...arcPts(d + cr, h - cr, cr, Math.PI / 2, Math.PI, 5),
      [d, yp + cr],
      [0, yp], // left pinch tip
      [d, yp - cr],
      [d, cr],
      ...arcPts(d + cr, cr, cr, Math.PI, Math.PI * 1.5, 5),
    ]
    return { path: poly(pts), textRect: { x: d + cr, y: 0, w: w - 2 * (d + cr), h }, width: w, height: h }
  },
  foldedCorner: (i) => {
    const { w, h } = i
    const c = Math.min(w, h) * 0.25
    return {
      path: [
        ...poly([[0, 0], [w, 0], [w, h - c], [w - c, h], [0, h]]),
        ['M', w - c, h], ['L', w - c, h - c], ['L', w, h - c],
      ],
      textRect: { x: 0, y: 0, w, h: h - c },
      width: w,
      height: h,
    }
  },
  smileyFace: (i) => {
    const { w, h } = i
    const d = Math.min(w, h) / 2
    const ex = w * 0.16
    const er = d * 0.12
    return {
      path: [
        ...circlePath(w / 2, h / 2, d),
        ...circlePath(w / 2 - ex, h * 0.4, er),
        ...circlePath(w / 2 + ex, h * 0.4, er),
        ['M', w / 2 - w * 0.2, h * 0.58],
        ['A', w * 0.2, h * 0.2, 0, 0, 0, w / 2 + w * 0.2, h * 0.58],
      ] as PathCmd[],
      textRect: inset(w, h, 0.3),
      width: w,
      height: h,
    }
  },
  noSmoking: (i) => {
    const { w, h } = i
    const cx = w / 2
    const cy = h / 2
    const R = Math.min(w, h) / 2
    // DrawingML `noSmoking`: ring thickness `dr = ss·adj` (adj default 0.1875);
    // the slash bar is `dr` wide and its ends are arcs of the INNER circle, so
    // the ring + bar are one region and the void splits into exactly two.
    const dr = Math.min(w, h) * adjOr(i.adj, 0, 0.1875)
    const rI = R - dr
    const bt = dr / 2
    const ang = Math.atan2(h, w) // upper-left → lower-right diagonal
    const dA = Math.asin(Math.min(1, bt / rI)) // half-angle the bar subtends on the inner circle
    return {
      path: [
        ...annularSector({ cx, cy, rOuter: R, rInner: rI, startAngle: 0, endAngle: Math.PI * 2 }),
        ...poly([
          ...arcPts(cx, cy, rI, ang - dA, ang + dA, 8),
          ...arcPts(cx, cy, rI, ang + Math.PI - dA, ang + Math.PI + dA, 8),
        ]),
      ],
      textRect: inset(w, h, 0.3),
      width: w,
      height: h,
    }
  },
  arc2: (i) => {
    // DrawingML `arc` with a fill: the definition's elliptical wedge (filled,
    // unstroked) + the open arc (stroked) — PowerPoint outlines only the curve.
    // Angles here are 0 = 12 o'clock, clockwise; default 0→90° = top-right quad.
    const deg = (v: number) => (((v - 90) % 360) + 360) % 360
    return fromDef('arc', { ...i, adj: [deg(adjOr(i.adj, 0, 0)), deg(adjOr(i.adj, 1, 90))] })
  },
  gear6: (i) => gearShape(i, 6),
  gear9: (i) => gearShape(i, 9),

  // ── banners ────────────────────────────────────────────

  wave: (i) => {
    const { w, h } = i
    const a = h * 0.12
    return {
      path: [
        ['M', 0, a],
        ['C', w * 0.3, -a, w * 0.7, a * 3, w, a],
        ['L', w, h - a],
        ['C', w * 0.7, h + a, w * 0.3, h - a * 3, 0, h - a],
        ['Z'],
      ] as PathCmd[],
      textRect: inset(w, h, 0.06, 0.2),
      width: w,
      height: h,
    }
  },
  doubleWave: (i) => {
    // two full waves top & bottom. Traced off a PowerPoint export: symmetric
    // control-point amplitude ≈0.209·h about a baseline inset ≈0.06·h, control
    // points at ⅓ / ⅔ of each half-wave.
    const { w, h } = i
    const A = h * 0.209
    const yb = h * 0.06
    const s = w / 6
    return {
      path: [
        ['M', 0, yb],
        ['C', s, yb - A, 2 * s, yb + A, w / 2, yb],
        ['C', w / 2 + s, yb - A, w / 2 + 2 * s, yb + A, w, yb],
        ['L', w, h - yb],
        ['C', w / 2 + 2 * s, h - yb + A, w / 2 + s, h - yb - A, w / 2, h - yb],
        ['C', 2 * s, h - yb + A, s, h - yb - A, 0, h - yb],
        ['Z'],
      ] as PathCmd[],
      textRect: inset(w, h, 0.06, 0.22),
      width: w,
      height: h,
    }
  },
  ribbon: (i) => ribbonShape(i, false),
  ribbon2: (i) => ribbonShape(i, true),
  verticalScroll: (i) => {
    const { w, h } = i
    const c = Math.min(w, h) * 0.14
    return {
      path: [
        ...poly([[c, 0], [w - c, 0], [w - c, h], [c, h]]), // body — full height, inset by a roll each side
        ...circlePath(w - c, c, c), // top-right curl
        ...circlePath(c, h - c, c), // bottom-left curl
      ],
      textRect: { x: c, y: c, w: w - 2 * c, h: h - 2 * c },
      width: w,
      height: h,
    }
  },
  horizontalScroll: (i) => {
    const { w, h } = i
    const c = Math.min(w, h) * 0.14
    return {
      path: [
        ...poly([[0, c], [w, c], [w, h - c], [0, h - c]]), // body — full width, inset by a roll top & bottom
        ...circlePath(c, h - c, c), // bottom-left curl
        ...circlePath(w - c, c, c), // top-right curl
      ],
      textRect: { x: c, y: c, w: w - 2 * c, h: h - 2 * c },
      width: w,
      height: h,
    }
  },
  irregularSeal1: (i) => sealShape(i, SEAL1_PTS),
  irregularSeal2: (i) => sealShape(i, SEAL2_PTS),

  // ── callouts ───────────────────────────────────────────

  // DrawingML wedge callouts: the body fills the whole w×h box; the tail tip
  // sits at (hc + adj1·w, vc + adj2·h) — defaults −0.20833 / 0.625, i.e. BELOW
  // the box (see `presetVisualBox`).
  wedgeRectCallout: (i) => {
    const { w, h } = i
    const e = wedgeEdges(i)
    return {
      path: poly([
        [0, 0], [e.x1, 0], e.top, [e.x2, 0], [w, 0],
        [w, e.y1], e.right, [w, e.y2], [w, h],
        [e.x2, h], e.bottom, [e.x1, h], [0, h],
        [0, e.y2], e.left, [0, e.y1],
      ]),
      textRect: full(w, h),
      width: w,
      height: h,
    }
  },
  wedgeRoundRectCallout: (i) => {
    const { w, h } = i
    const e = wedgeEdges(i)
    const u = Math.min(w, h) * adjOr(i.adj, 2, 0.16667)
    const P = (p: [number, number]): PathCmd => ['L', p[0], p[1]]
    return {
      path: [
        ['M', 0, u],
        ['A', u, u, 0, 0, 1, u, 0],
        P([e.x1, 0]), P(e.top), P([e.x2, 0]), P([w - u, 0]),
        ['A', u, u, 0, 0, 1, w, u],
        P([w, e.y1]), P(e.right), P([w, e.y2]), P([w, h - u]),
        ['A', u, u, 0, 0, 1, w - u, h],
        P([e.x2, h]), P(e.bottom), P([e.x1, h]), P([u, h]),
        ['A', u, u, 0, 0, 1, 0, h - u],
        P([0, e.y2]), P(e.left), P([0, e.y1]),
        ['Z'],
      ] as PathCmd[],
      textRect: full(w, h),
      width: w,
      height: h,
    }
  },
  wedgeEllipseCallout: (i) => {
    // tail = the tip plus the ellipse points ±11° (parametric) either side of
    // the tip's direction; the ellipse runs the long way round between them.
    const { w, h } = i
    const dx = w * adjOr(i.adj, 0, -0.20833)
    const dy = h * adjOr(i.adj, 1, 0.625)
    const pang = Math.atan2(dy * w, dx * h)
    const at = (a: number): [number, number] => [w / 2 + (w / 2) * Math.cos(a), h / 2 + (h / 2) * Math.sin(a)]
    const [x1, y1] = at(pang + 11 * DEG)
    const [x2, y2] = at(pang - 11 * DEG)
    return {
      path: [
        ['M', w / 2 + dx, h / 2 + dy],
        ['L', x1, y1],
        ['A', w / 2, h / 2, 0, 1, 1, x2, y2],
        ['Z'],
      ] as PathCmd[],
      textRect: inset(w, h, 0.146447),
      width: w,
      height: h,
    }
  },
  cloudCallout: (i) => {
    // CLOUD_CALLOUT: the cloud fills the nominal box; a 3-bubble tail descends
    // to a target below-left. Traced off a PowerPoint export — the last two
    // bubbles fall OUTSIDE [0,w]×[0,h] (see `visualBox`).
    const { w, h } = i
    const s = Math.min(w, h)
    return {
      path: [
        ...BUILDERS.cloud(i).path,
        ...circlePath(w * 0.252, h * 1.007, s * 0.083),
        ...circlePath(w * 0.22, h * 1.092, s * 0.056),
        ...circlePath(w * 0.208, h * 1.125, s * 0.028),
      ],
      textRect: inset(w, h, 0.22),
      width: w,
      height: h,
    }
  },

  // ── action buttons ─────────────────────────────────────

  // DrawingML action buttons are a plain sharp-cornered rectangle; the glyph is
  // a set of filled facets, shaded like a bevel. Facet tones measured off a
  // PowerPoint export vs the #CAD8EF fill: dark 0.60, mid 0.80, light 1.08.
  // Geometry below is in fractions of the (square) button, snapped to that same
  // export — apex/edge insets land on 1/8, 3/16, 7/8, …
  actionButtonBlank: (i) => rectFamily(i, [0, 0, 0, 0]),
  actionButtonHome: (i) =>
    actionButton(i, [
      { pts: [[0.5, 0.125], [0.875, 0.5], [0.125, 0.5]], k: AB_DK }, // roof
      { pts: [[0.219, 0.5], [0.781, 0.5], [0.781, 0.875], [0.219, 0.875]], k: AB_MD }, // walls
      { pts: [[0.641, 0.172], [0.734, 0.172], [0.734, 0.359], [0.641, 0.266]], k: AB_DK }, // chimney
      { pts: [[0.453, 0.688], [0.547, 0.688], [0.547, 0.875], [0.453, 0.875]], k: AB_DK }, // door
    ]),
  actionButtonForwardNext: (i) => actionButton(i, [{ pts: [[0.875, 0.5], [0.125, 0.125], [0.125, 0.875]], k: AB_DK }]),
  actionButtonBackPrevious: (i) => actionButton(i, [{ pts: [[0.125, 0.5], [0.875, 0.125], [0.875, 0.875]], k: AB_DK }]),
  actionButtonInformation: (i) =>
    actionButton(i, [
      { pts: circleN(0.5, 0.5, 0.375, 40), k: AB_DK }, // disc
      { pts: circleN(0.5, 0.219, 0.07, 20), k: AB_LT }, // dot of the "i"
      {
        pts: [
          [0.359, 0.359], [0.57, 0.359], [0.57, 0.734], [0.641, 0.734], [0.641, 0.781],
          [0.359, 0.781], [0.359, 0.734], [0.43, 0.734], [0.43, 0.406], [0.359, 0.406],
        ],
        k: AB_LT,
      }, // serif stem of the "i"
    ]),
  actionButtonBeginning: (i) =>
    actionButton(i, [
      { pts: [[0.125, 0.125], [0.219, 0.125], [0.219, 0.875], [0.125, 0.875]], k: AB_DK }, // bar
      { pts: [[0.3125, 0.5], [0.875, 0.125], [0.875, 0.875]], k: AB_DK }, // triangle
    ]),
  actionButtonEnd: (i) =>
    actionButton(i, [
      { pts: [[0.781, 0.125], [0.875, 0.125], [0.875, 0.875], [0.781, 0.875]], k: AB_DK }, // bar
      { pts: [[0.6875, 0.5], [0.125, 0.125], [0.125, 0.875]], k: AB_DK }, // triangle
    ]),
  actionButtonHelp: (i) =>
    actionButton(i, [
      { pts: [...circleN(0.5, 0.339, 0.214, 24).slice(2, 19), ...circleN(0.5, 0.339, 0.107, 24).slice(2, 19).reverse()], k: AB_DK }, // hook
      { pts: [[0.446, 0.42], [0.554, 0.42], [0.554, 0.63], [0.446, 0.63]], k: AB_DK }, // stem
      { pts: circleN(0.5, 0.795, 0.08, 20), k: AB_DK }, // dot
    ]),
  actionButtonDocument: (i) =>
    actionButton(i, [
      { pts: [[0.219, 0.125], [0.594, 0.125], [0.781, 0.3125], [0.781, 0.875], [0.219, 0.875]], k: AB_MD }, // page
      { pts: [[0.594, 0.125], [0.594, 0.3125], [0.781, 0.3125]], k: AB_DK }, // dog-ear
    ]),
  // return / sound / movie are on a later slide — geometry unverified, only the
  // facet tone corrected here (was k:1.5, which clipped the glyph to white).
  actionButtonReturn: (i) =>
    actionButton(i, [
      { pts: [...circleN(0.5, 0.5, 0.26, 24).slice(2, 15), ...circleN(0.5, 0.5, 0.14, 24).slice(2, 15).reverse()], k: AB_DK }, // arc band
      { pts: [[0.5, 0.14], [0.66, 0.34], [0.34, 0.34]], k: AB_DK }, // head
    ]),
  actionButtonSound: (i) =>
    actionButton(i, [
      { pts: [[0.24, 0.42], [0.38, 0.42], [0.54, 0.28], [0.54, 0.72], [0.38, 0.58], [0.24, 0.58]], k: AB_DK }, // speaker
      { pts: [[0.62, 0.44], [0.72, 0.44], [0.72, 0.5], [0.62, 0.5]], k: AB_DK }, // wave 1
      { pts: [[0.62, 0.56], [0.78, 0.56], [0.78, 0.62], [0.62, 0.62]], k: AB_DK }, // wave 2
    ]),
  actionButtonMovie: (i) =>
    actionButton(i, [
      { pts: [[0.22, 0.34], [0.78, 0.34], [0.78, 0.66], [0.22, 0.66]], k: AB_DK }, // frame
      { pts: [[0.45, 0.42], [0.6, 0.5], [0.45, 0.58]], k: AB_MD }, // play triangle
    ]),

  leftArrowCallout: (i) => {
    const g = BUILDERS.rightArrowCallout(i)
    return { path: mirrorX(g.path, i.w), textRect: { x: i.w * 0.25, y: 0, w: i.w * 0.55, h: i.h }, width: i.w, height: i.h }
  },
  upArrowCallout: (i) => {
    const g = BUILDERS.rightArrowCallout({ ...i, w: i.h, h: i.w })
    return {
      path: g.path.map((c): PathCmd => (c[0] === 'Z' ? c : [c[0], c[2] as number, i.h - (c[1] as number)] as PathCmd)),
      textRect: { x: 0, y: i.h * 0.35, w: i.w, h: i.h * 0.65 },
      width: i.w,
      height: i.h,
    }
  },
  upDownArrowCallout: (i) => {
    const g = BUILDERS.leftRightArrowCallout({ ...i, w: i.h, h: i.w })
    return {
      path: g.path.map((c): PathCmd => (c[0] === 'Z' ? c : [c[0], c[2] as number, i.h - (c[1] as number)] as PathCmd)),
      textRect: inset(i.w, i.h, 0.3),
      width: i.w,
      height: i.h,
    }
  },
  quadArrowCallout: (i) => {
    const { w, h } = i
    const s = Math.min(w, h)
    const th = s * 0.13 // arm half-thickness
    const head = s * 0.16
    const cw = s * adjOr(i.adj, 0, 0.3) // central callout box half-size
    const cx = w / 2
    const cy = h / 2
    return {
      path: poly([
        [cx, 0], [cx + head, head], [cx + th, head], [cx + th, cy - cw], [cx + cw, cy - cw],
        [cx + cw, cy - th], [w - head, cy - th], [w - head, cy - head], [w, cy], [w - head, cy + head],
        [w - head, cy + th], [cx + cw, cy + th], [cx + cw, cy + cw], [cx + th, cy + cw],
        [cx + th, h - head], [cx + head, h - head], [cx, h], [cx - head, h - head], [cx - th, h - head],
        [cx - th, cy + cw], [cx - cw, cy + cw], [cx - cw, cy + th], [head, cy + th], [head, cy + head],
        [0, cy], [head, cy - head], [head, cy - th], [cx - cw, cy - th], [cx - cw, cy - cw],
        [cx - th, cy - cw], [cx - th, head], [cx - head, head],
      ]),
      textRect: { x: cx - cw, y: cy - cw, w: 2 * cw, h: 2 * cw },
      width: w,
      height: h,
    }
  },

  bentUpArrow: (i) => {
    // transpose `bentArrow` (points right, elbow bottom-left) then flip Y so it
    // points UP with the elbow bottom-right, matching DrawingML.
    const g = BUILDERS.bentArrow({ ...i, w: i.h, h: i.w })
    return {
      path: g.path.map((c): PathCmd =>
        c[0] === 'Z' ? c : ([c[0], i.w - (c[2] as number), i.h - (c[1] as number)] as PathCmd),
      ),
      textRect: inset(i.w, i.h, 0.25),
      width: i.w,
      height: i.h,
    }
  },
  leftUpArrow: (i) => {
    const { w, h } = i
    const s = Math.min(w, h)
    const t = s * adjOr(i.adj, 0, 0.22) // limb thickness
    const hh = s * 0.16 // head overhang each side
    const th = t / 2 + hh // head half-extent
    return {
      path: poly([
        [w - th, 0], // up tip
        [w, hh], // up head right base
        [w - th + t / 2, hh],
        [w - th + t / 2, h], // vertical limb right → bottom
        [hh, h],
        [0, h - th], // left tip
        [hh, h - th - t / 2],
        [w - th - t / 2, h - th - t / 2], // left limb top → vertical limb
        [w - th - t / 2, hh],
        [w - 2 * th, hh], // up head left base
      ]),
      textRect: { x: 0, y: hh, w: w - t, h: h - t },
      width: w,
      height: h,
    }
  },
  leftRightUpArrow: (i) => {
    const { w, h } = i
    const s = Math.min(w, h)
    const t = s * adjOr(i.adj, 0, 0.2)
    const hh = s * 0.16 // head overhang
    const th = t / 2 + hh
    const cx = w / 2
    const hy = h - th // horizontal bar centre y
    return {
      path: poly([
        [cx, 0], // up tip
        [cx + th, hh], [cx + t / 2, hh],
        [cx + t / 2, hy - t / 2], // stem right → bar
        [w - hh, hy - t / 2], [w - hh, hy - th],
        [w, hy], // right tip
        [w - hh, hy + th], [w - hh, hy + t / 2],
        [hh, hy + t / 2], [hh, hy + th],
        [0, hy], // left tip
        [hh, hy - th], [hh, hy - t / 2],
        [cx - t / 2, hy - t / 2], // bar → stem left
        [cx - t / 2, hh], [cx - th, hh],
      ]),
      textRect: { x: cx - t / 2, y: hh, w: t, h: hy - t / 2 - hh },
      width: w,
      height: h,
    }
  },

  curvedRightArrow: (i) => curvedArrow(i, 'right'),
  curvedLeftArrow: (i) => curvedArrow(i, 'left'),
  curvedUpArrow: (i) => curvedArrow(i, 'up'),
  curvedDownArrow: (i) => curvedArrow(i, 'down'),
  circularArrow: (i) => circularArrowShape(i, 'r'),

  cornerTabs: (i) => {
    const { w, h } = i
    const s = i.adj?.[0] != null ? Math.min(w, h) * adjOr(i.adj, 0, 0) : Math.hypot(w, h) / 20 // DrawingML md/20
    return {
      path: [
        ...poly([[0, 0], [s, 0], [0, s]]),
        ...poly([[w, 0], [w, s], [w - s, 0]]),
        ...poly([[w, h], [w - s, h], [w, h - s]]),
        ...poly([[0, h], [0, h - s], [s, h]]),
      ],
      textRect: inset(w, h, 0.2),
      width: w,
      height: h,
    }
  },
  flowChartOfflineStorage: (i) => {
    const { w, h } = i
    return {
      path: [
        ...poly([[0, 0], [w, 0], [w / 2, h]]), // downward triangle
        ...poly([[w * 0.18, h * 0.62], [w * 0.82, h * 0.62], [w * 0.72, h * 0.82], [w * 0.28, h * 0.82]]), // bar
      ],
      textRect: { x: w * 0.2, y: 0, w: w * 0.6, h: h * 0.5 },
      width: w,
      height: h,
    }
  },
  ellipseRibbon: (i) => ellipseRibbonShape(i, true),
  ellipseRibbon2: (i) => ellipseRibbonShape(i, false),

  chartPlus: (i) => chartFrame(i, 'plus'),
  chartX: (i) => chartFrame(i, 'x'),
  chartStar: (i) => chartFrame(i, 'star'),

  callout1: (i) => lineCallout(i, 1, false),
  callout2: (i) => lineCallout(i, 2, false),
  callout3: (i) => lineCallout(i, 3, false),
  borderCallout1: (i) => lineCallout(i, 1, false),
  borderCallout2: (i) => lineCallout(i, 2, false),
  borderCallout3: (i) => lineCallout(i, 3, false),
  accentCallout1: (i) => lineCallout(i, 1, true),
  accentCallout2: (i) => lineCallout(i, 2, true),
  accentCallout3: (i) => lineCallout(i, 3, true),
  accentBorderCallout1: (i) => lineCallout(i, 1, true),
  accentBorderCallout2: (i) => lineCallout(i, 2, true),
  accentBorderCallout3: (i) => lineCallout(i, 3, true),

  leftCircularArrow: (i) => {
    // circularArrow reflected top-to-bottom: band over the BOTTOM, head upper-right.
    const g = circularArrowShape(i, 'r')
    return {
      path: g.path.map((c): PathCmd => (c[0] === 'Z' ? c : ([c[0], c[1] as number, i.h - (c[2] as number)] as PathCmd))),
      textRect: g.textRect,
      width: i.w,
      height: i.h,
    }
  },
  leftRightCircularArrow: (i) => circularArrowShape(i, 'lr'),
  funnel: (i) => {
    // DrawingML `funnel` (presetShapeDefinitions.xml): a rim ellipse wd2 × hd4
    // centred at y = hd4, walls leaving it at ±da (8° on the unit ellipse), a
    // spout ellipse wd2/4 × hd4/4 resting on the baseline, and the rim opening
    // (inset ss/20) cut out as a hole by reversed winding.
    const { w, h } = i
    const hc = w / 2
    const wd2 = w / 2
    const hd4 = h / 4
    const d = Math.min(w, h) / 20
    const rw2 = wd2 - d
    const rh2 = hd4 - d
    const rw3 = wd2 / 4
    const rh3 = hd4 / 4
    const vc3 = h - rh3
    const da = Math.atan2(hd4 * Math.sin(8 * DEG), wd2 * Math.cos(8 * DEG))
    const [x1, y1] = ellAt(hc, hd4, wd2, hd4, Math.PI - da)
    const [xr, yr] = ellAt(hc, hd4, wd2, hd4, da)
    const [x3, y3] = ellAt(hc, vc3, rw3, rh3, da)
    const [x4, y4] = ellAt(hc, vc3, rw3, rh3, Math.PI - da)
    return {
      path: [
        ['M', x1, y1],
        ['A', wd2, hd4, 0, 1, 1, xr, yr], // over the rim (180° + 2·da, clockwise)
        ['L', x3, y3], // right wall
        ['A', rw3, rh3, 0, 0, 1, x4, y4], // under the spout (180° − 2·da)
        ['Z'], // left wall
        ['M', hc - rw2, hd4], // rim opening, counter-clockwise → hole
        ['A', rw2, rh2, 0, 1, 0, hc + rw2, hd4],
        ['A', rw2, rh2, 0, 1, 0, hc - rw2, hd4],
        ['Z'],
      ] as PathCmd[],
      textRect: { x: w * 0.2, y: hd4 * 2, w: w * 0.6, h: h * 0.4 },
      width: w,
      height: h,
    }
  },
  leftRightRibbon: (i) => {
    const { w, h } = i
    // DrawingML `leftRightRibbon` (read off a PowerPoint export): a narrow
    // centre knot with a triangular arrow-head each side, the heads offset in
    // opposite directions (left head top-aligned, right head bottom-aligned) for
    // the twisted-ribbon look.
    const kL = 0.469 * w
    const kR = 0.531 * w
    return {
      path: poly([
        [0, 0.408 * h], // left tip
        [kL, 0], // knot top-left
        [kR, 0], // knot top-right
        [kR, 0.185 * h], // right head top corner
        [w, 0.592 * h], // right tip
        [kR, h], // knot bottom-right
        [kL, h], // knot bottom-left
        [kL, 0.815 * h], // left head bottom corner
      ]),
      textRect: { x: kL, y: h * 0.185, w: kR - kL, h: h * 0.63 },
      width: w,
      height: h,
    }
  },
  lineInv: (i) => {
    // DrawingML `lineInv` is a degenerate diagonal line — emit a hairline ribbon
    // bottom-left → top-right so it has area to fill.
    const { w, h } = i
    const t = Math.min(w, h) * 0.03
    return {
      path: poly([[0, h - t], [w - t, 0], [w, 0], [w, t], [t, h], [0, h]]),
      textRect: inset(w, h, 0.3),
      width: w,
      height: h,
    }
  },
  nonIsoscelesTrapezoid: (i) => {
    const { w, h } = i
    const ss = Math.min(w, h)
    const l = ss * adjOr(i.adj, 0, 0.25) // top-left inset (DrawingML `ss·adj1`)
    const r = ss * adjOr(i.adj, 1, 0.25) // top-right inset (`ss·adj2`)
    return {
      path: poly([[l, 0], [w - r, 0], [w, h], [0, h]]),
      textRect: { x: Math.max(l, 0) + w * 0.05, y: h * 0.1, w: w * 0.6, h: h * 0.8 },
      width: w,
      height: h,
    }
  },
  snip2SameRect: (i) => {
    const a = adjOr(i.adj, 0, 0.16667)
    const b = adjOr(i.adj, 1, 0)
    return rectFamily(i, [a, a, b, b], [true, true, true, true])
  },
  plaqueTabs: (i) => {
    const { w, h } = i
    const s = i.adj?.[0] != null ? Math.min(w, h) * adjOr(i.adj, 0, 0) : Math.hypot(w, h) / 20 // DrawingML md/20
    // concave quarter-circle tab in each corner (arc bulging toward the centre)
    return {
      path: [
        ['M', 0, 0], ['L', s, 0], ['A', s, s, 0, 0, 1, 0, s], ['Z'],
        ['M', w, 0], ['L', w, s], ['A', s, s, 0, 0, 1, w - s, 0], ['Z'],
        ['M', w, h], ['L', w - s, h], ['A', s, s, 0, 0, 1, w, h - s], ['Z'],
        ['M', 0, h], ['L', 0, h - s], ['A', s, s, 0, 0, 1, s, h], ['Z'],
      ] as PathCmd[],
      textRect: inset(w, h, 0.2),
      width: w,
      height: h,
    }
  },
  squareTabs: (i) => {
    const { w, h } = i
    const s = i.adj?.[0] != null ? Math.min(w, h) * adjOr(i.adj, 0, 0) : Math.hypot(w, h) / 20 // DrawingML md/20
    return {
      path: [
        ...poly([[0, 0], [s, 0], [s, s], [0, s]]),
        ...poly([[w - s, 0], [w, 0], [w, s], [w - s, s]]),
        ...poly([[w - s, h - s], [w, h - s], [w, h], [w - s, h]]),
        ...poly([[0, h - s], [s, h - s], [s, h], [0, h]]),
      ],
      textRect: inset(w, h, 0.25),
      width: w,
      height: h,
    }
  },
  swooshArrow: (i) => {
    // a tapered comet arrow along a quadratic curve — thin tail, thick head.
    const { w, h } = i
    const s = Math.min(w, h)
    const P = (t: number): [number, number] => {
      const m = 1 - t
      return [
        m * m * (w * 0.07) + 2 * m * t * (w * 0.3) + t * t * (w * 0.62),
        m * m * (h * 0.9) + 2 * m * t * (h * 0.16) + t * t * (h * 0.34),
      ]
    }
    const n = 16
    const top: [number, number][] = []
    const bot: [number, number][] = []
    for (let k = 0; k <= n; k++) {
      const t = k / n
      const [x, y] = P(t)
      const [x2, y2] = P(Math.min(1, t + 0.02))
      const L = Math.hypot(x2 - x, y2 - y) || 1
      const hw = (0.02 + 0.11 * t) * s
      top.push([x - ((y2 - y) / L) * hw, y + ((x2 - x) / L) * hw])
      bot.push([x + ((y2 - y) / L) * hw, y - ((x2 - x) / L) * hw])
    }
    const [hx, hy] = P(1)
    const [px, py] = P(0.98)
    const ang = Math.atan2(hy - py, hx - px)
    const hl = s * 0.2
    const hb = s * 0.15
    return {
      path: poly([
        ...top,
        [hx + Math.sin(ang) * hb, hy - Math.cos(ang) * hb],
        [hx + Math.cos(ang) * hl, hy + Math.sin(ang) * hl],
        [hx - Math.sin(ang) * hb, hy + Math.cos(ang) * hb],
        ...bot.reverse(),
      ]),
      textRect: inset(w, h, 0.32),
      width: w,
      height: h,
    }
  },
}

/** A polygon approximation of a circle — `n` points on a unit-box ellipse. */
function circleN(cxF: number, cyF: number, rF: number, n = 16): [number, number][] {
  const out: [number, number][] = []
  for (let k = 0; k < n; k++) {
    const a = (k / n) * Math.PI * 2
    out.push([cxF + rF * Math.cos(a), cyF + rF * Math.sin(a)])
  }
  return out
}

const pAt = (cx: number, cy: number, r: number, a: number): [number, number] => [
  cx + r * Math.cos(a),
  cy + r * Math.sin(a),
]

/** The shared edge guides of `wedgeRectCallout` / `wedgeRoundRectCallout`: the
 *  tail's base sits on the edge the tip points at (x/y ∈ {2,5,7,10}/12), and
 *  every other edge carries a degenerate on-edge point (spec `xt,yt`, …). */
function wedgeEdges(i: PresetInput) {
  const { w, h } = i
  const dx = w * adjOr(i.adj, 0, -0.20833)
  const dy = h * adjOr(i.adj, 1, 0.625)
  const tip: [number, number] = [w / 2 + dx, h / 2 + dy]
  const dz = Math.abs(dy) - Math.abs((dx * h) / w) // > 0 → tail on top / bottom
  const x1 = (w * (dx > 0 ? 7 : 2)) / 12
  const x2 = (w * (dx > 0 ? 10 : 5)) / 12
  const y1 = (h * (dy > 0 ? 7 : 2)) / 12
  const y2 = (h * (dy > 0 ? 10 : 5)) / 12
  const pick = (onTail: boolean, edge: [number, number]): [number, number] => (onTail ? tip : edge)
  return {
    x1,
    x2,
    y1,
    y2,
    left: pick(dz <= 0 && dx <= 0, [0, y1]),
    top: pick(dz > 0 && dy <= 0, [x1, 0]),
    right: pick(dz <= 0 && dx > 0, [w, y1]),
    bottom: pick(dz > 0 && dy > 0, [x1, h]),
  }
}

/** Point on an ellipse at DrawingML's visual angle `a` (the ray from the
 *  centre at `a`, not the parametric angle) — how `arcTo` stAng/swAng land. */
function ellAt(cx: number, cy: number, rx: number, ry: number, a: number): [number, number] {
  const n = (rx * ry) / Math.hypot(ry * Math.cos(a), rx * Math.sin(a))
  return [cx + n * Math.cos(a), cy + n * Math.sin(a)]
}

/** A quarter-ish curved arrow: an arc band with a triangular head at the
 *  leading end. `dir` selects which way it curves / points. */
function curvedArrow(i: PresetInput, dir: 'right' | 'left' | 'up' | 'down'): RawShape {
  const { w, h } = i
  // Base = `curvedRightArrow`: an elliptical band centred near the box centre,
  // tail cut vertically at the LEFT edge (~9 o'clock), sweeping clockwise up
  // over the top and down the right side (~270°) to a rightward arrow-head that
  // exits on the right, a little below the middle.
  const s = Math.min(w, h)
  const t = s * Math.min(Math.max(adjOr(i.adj, 0, 0.24), 0.08), 0.4) // band thickness
  const cx = w * 0.5
  const cy = h * 0.52
  const rOx = w * 0.5 - t * 0.5
  const rOy = h * 0.5 - t * 0.5
  const rIx = rOx - t
  const rIy = rOy - t
  const ell = (rx: number, ry: number, a: number): [number, number] => [cx + rx * Math.cos(a), cy + ry * Math.sin(a)]
  // a = 0 → +x (right). Tail at 180° (left), sweep clockwise over the top to the
  // head at ~ +25° on the right. (~155° — a partial curl; the fuller DrawingML
  // loop still needs proper elliptical-band math.)
  const tailA = Math.PI
  const headA = Math.PI * 0.14
  const n = 40
  const outer: [number, number][] = []
  const inner: [number, number][] = []
  for (let k = 0; k <= n; k++) {
    const a = tailA - (tailA - headA) * (k / n)
    outer.push(ell(rOx, rOy, a))
    inner.push(ell(rIx, rIy, a))
  }
  const tip = ell((rOx + rIx) / 2, (rOy + rIy) / 2, headA - Math.PI * 0.13)
  const hOut = ell(rOx + t * 0.85, rOy + t * 0.85, headA)
  const hIn = ell(Math.max(rIx - t * 0.85, 2), Math.max(rIy - t * 0.85, 2), headA)
  let pts: [number, number][] = [...outer, hOut, tip, hIn, ...inner.reverse()]
  if (dir === 'left') pts = pts.map(([x, y]): [number, number] => [w - x, y])
  else if (dir === 'up') pts = pts.map(([x, y]): [number, number] => [(y * w) / h, h - (x * h) / w])
  else if (dir === 'down') pts = pts.map(([x, y]): [number, number] => [(y * w) / h, (x * h) / w])
  return { path: poly(pts), textRect: inset(w, h, 0.3), width: w, height: h }
}

/** CHART_PLUS / CHART_X / CHART_STAR — a thin square frame with internal bars. */
function chartFrame(i: PresetInput, kind: 'plus' | 'x' | 'star'): RawShape {
  const { w, h } = i
  // DrawingML's chartPlus/X/Star are `fill="none"` line shapes drawn over the
  // shape's filled bounding box: chartPlus = `+` (v + h centre lines), chartX =
  // `X` (both diagonals), chartStar = `\ / |` (both diagonals + vertical, no
  // horizontal). Emit the box as a filled+stroked rect, then each divider as an
  // OPEN 2-point subpath — zero area so the fill ignores it, but the stroke
  // draws it as a hairline.
  const seg = (x1: number, y1: number, x2: number, y2: number): PathCmd[] => [
    ['M', x1, y1],
    ['L', x2, y2],
  ]
  const diag = [...seg(0, 0, w, h), ...seg(w, 0, 0, h)]
  const vh = [...seg(w / 2, 0, w / 2, h), ...seg(0, h / 2, w, h / 2)]
  const lines =
    kind === 'plus' ? vh : kind === 'x' ? diag : [...diag, ...seg(w / 2, 0, w / 2, h)]
  return {
    path: [...poly([[0, 0], [w, 0], [w, h], [0, h]]), ...lines],
    textRect: inset(w, h, 0.25),
    width: w,
    height: h,
  }
}

/** GEAR_6 / GEAR_9 — `n` trapezoidal teeth on a body circle, tips at the box edge. */
function gearShape(i: PresetInput, n: number): RawShape {
  const cx = i.w / 2
  const cy = i.h / 2
  const rT = Math.min(i.w, i.h) / 2
  const rB = rT * Math.min(Math.max(adjOr(i.adj, 0, 0.7), 0.4), 0.92)
  const wt = (Math.PI / n) * 0.26
  const wr = (Math.PI / n) * 0.52
  const pts: [number, number][] = []
  for (let k = 0; k < n; k++) {
    const a0 = (k / n) * Math.PI * 2 - Math.PI / 2
    const aPrev = ((k - 1) / n) * Math.PI * 2 - Math.PI / 2 + wr
    pts.push(...arcPts(cx, cy, rB, aPrev, a0 - wr, 4))
    pts.push(pAt(cx, cy, rT, a0 - wt), pAt(cx, cy, rT, a0 + wt), pAt(cx, cy, rB, a0 + wr))
  }
  return { path: poly(pts), textRect: inset(i.w, i.h, 0.3), width: i.w, height: i.h }
}

/** A circular-arrow ring with a triangular head at one or both ends.
 *  `ends`: 'r' head at the leading end, 'l' at the tail, 'lr' both. */
function circularArrowShape(i: PresetInput, ends: 'r' | 'l' | 'lr'): RawShape {
  const { w, h } = i
  const cx = w / 2
  const cy = h * 0.5
  const t = (Math.min(w, h) / 2) * adjOr(i.adj, 0, 0.16)
  const rO = Math.min(w, h) / 2 - t * 0.75
  const rI = rO - t
  const rM = (rO + rI) / 2
  // DrawingML `circularArrow` renders as a ~240° band: tail low-left, sweeping
  // over the LEFT, TOP and RIGHT to a head low-right that points down. Both ends
  // sit near the bottom (open gap at the bottom). Not a near-full ring.
  const sweep = ends === 'lr' ? Math.PI * 1.05 : Math.PI * 1.32
  const a0 = Math.PI * 0.85 // tail, lower-left
  const a1 = a0 + sweep // head, lower-right — over the top
  const n = 48
  const outer: [number, number][] = []
  const inner: [number, number][] = []
  for (let k = 0; k <= n; k++) {
    const a = a0 + (a1 - a0) * (k / n)
    outer.push(pAt(cx, cy, rO, a))
    inner.push(pAt(cx, cy, rI, a))
  }
  const head = (ang: number, dir: number): [number, number][] => [
    pAt(cx, cy, rO + t * 0.7, ang),
    pAt(cx, cy, rM, ang + dir * 0.6),
    pAt(cx, cy, rI - t * 0.7, ang),
  ]
  // leading end = a1 (lower-right), tail end = a0 (lower-left)
  const atHead: [number, number][] = ends === 'r' || ends === 'lr' ? head(a1, +1) : []
  const atTail: [number, number][] = ends === 'l' || ends === 'lr' ? head(a0, -1) : []
  return {
    path: poly([...outer, ...atHead, ...inner.reverse(), ...atTail.slice().reverse()]),
    textRect: inset(w, h, 0.32),
    width: w,
    height: h,
  }
}

/** LINE_CALLOUT_* — the text box IS the full nominal w×h rect; a `segs`-segment
 *  leader runs from just outside the left edge to a target below-left of the box,
 *  and (when `accent`) a full-height bar sits just outside the left edge. Leader
 *  and bar are emitted as OPEN polylines (no fill area) so they read as strokes,
 *  matching DrawingML. Geometry traced off a PowerPoint export — the leader and
 *  bar deliberately fall OUTSIDE [0,w]×[0,h] (see `visualBox`). */
function lineCallout(i: PresetInput, segs: number, accent: boolean): RawShape {
  const { w, h } = i
  const barX = -w / 12 // -0.0833·w — accent bar / leader-foot x
  const elbowX = -w / 6 // -0.1667·w — leader elbow
  const start: [number, number] = [barX, h * 0.1875] // leader root (3/16 down the left edge)
  const parts: PathCmd[] = [...poly([[0, 0], [w, 0], [w, h], [0, h]])] // text box
  if (accent) parts.push(['M', barX, 0], ['L', barX, h]) // accent bar (open → stroke only)
  const via: [number, number][] =
    segs <= 1
      ? [start, [-w * 0.3833, h * 1.125]]
      : segs === 2
        ? [start, [elbowX, start[1]], [-w * 0.4667, h * 1.125]]
        : [start, [elbowX, start[1]], [elbowX, h], [barX, h * 1.1296]]
  // each segment as its own 2-point subpath — an open polyline of ≥3 points is
  // implicitly closed by the fill and would paint a spurious triangle.
  for (let k = 1; k < via.length; k++) {
    parts.push(['M', via[k - 1][0], via[k - 1][1]], ['L', via[k][0], via[k][1]])
  }
  return {
    path: parts,
    textRect: { x: 0, y: 0, w, h },
    width: w,
    height: h,
  }
}

/** DOWN_RIBBON (`up` = false) / UP_RIBBON: a banner — two tails at the top,
 *  centre panel dropping below, notched tail ends, small fold shades. */
function ribbonShape(i: PresetInput, up: boolean): RawShape {
  const { w, h } = i
  // DrawingML `ribbon` (unit box, read off a PowerPoint export): a raised centre
  // band (fold lines at x 1/4 and 3/4), a front face hanging to the full height,
  // and two forked tails ending 5/6 down with a mid-height V-notch.
  const X = (f: number): number => f * w
  const Y = (f: number): number => (up ? 1 - f : f) * h
  const fold = 1 / 6 // band underside
  const tail = 5 / 6 // tail bottom
  const cL = 0.25
  const cR = 0.75
  const fx = 0.125 // fold-flap horizontal run
  const r = h * 0.042 // front-face bottom corner radius
  const P = Math.PI
  // front-face bottom: rounded on the hanging face, kept square when flipped up
  const faceBottom: [number, number][] = up
    ? [[X(cR), Y(1)], [X(cL), Y(1)]]
    : [
        [X(cR), h - r],
        ...arcPts(X(cR) - r, h - r, r, 0, 0.5 * P, 4),
        [X(cL) + r, h],
        ...arcPts(X(cL) + r, h - r, r, 0.5 * P, P, 4),
      ]
  const cmds = poly([
    [X(0), Y(0)], [X(cL + fx), Y(0)], // left tail top → fold flap
    [X(cL), Y(fold)], [X(cR), Y(fold)], // band underside
    [X(cR - fx), Y(0)], [X(1), Y(0)], // fold flap → right tail top
    [X(0.875), Y(0.5 * tail)], // right V-notch inner point
    [X(1), Y(tail)], [X(cR), Y(tail)],
    ...faceBottom,
    [X(cL), Y(tail)], [X(0), Y(tail)],
    [X(0.125), Y(0.5 * tail)], // left V-notch inner point
  ])
  const shades: { path: PathCmd[]; k: number }[] = [
    { path: poly([[X(cL + fx), Y(0.042)], [X(cL), Y(fold)], [X(cL + fx), Y(fold)]]), k: 0.8 },
    { path: poly([[X(cR - fx), Y(0.042)], [X(cR), Y(fold)], [X(cR - fx), Y(fold)]]), k: 0.8 },
  ]
  return {
    path: cmds,
    shades,
    textRect: { x: X(cL), y: up ? 0 : h * fold, w: X(cR) - X(cL), h: h * tail },
    width: w,
    height: h,
  }
}

/** CURVED_DOWN_RIBBON (`down`) / CURVED_UP_RIBBON: a banner whose centre panel
 *  bows (down / up), two side tails ending in swallow-tail notches, and one
 *  folded flap carrying a darker facet. Traced vertex-for-vertex off a
 *  PowerPoint export (square box): x keyed to the middle-half centre panel,
 *  y to measured fractions of h. */
function ellipseRibbonShape(i: PresetInput, down: boolean): RawShape {
  const { w, h } = i
  const cx = w / 2
  const halfW = w * 0.25 // centre-panel half-width
  const fx = w * 0.125 // fold horizontal run
  const cL = cx - halfW
  const cR = cx + halfW
  const k = halfW / 3 // bowed-edge control-point reach
  const Y = (f: number): number => (down ? f : 1 - f) * h
  const C = (x1: number, f1: number, x2: number, f2: number, x: number, f: number): PathCmd =>
    ['C', x1, Y(f1), x2, Y(f2), x, Y(f)]
  const path: PathCmd[] = [
    ['M', 0, Y(0)],
    C(fx, 0.0625, cL, 0.1016, cL + fx, 0.1173), // left tail top
    ['L', cL, Y(0.2188)],
    C(cx - k, 0.2604, cx + k, 0.2604, cR, 0.2188), // panel top edge (bowed)
    ['L', cR - fx, Y(0.1173)],
    C(cR, 0.1016, w - fx, 0.0625, w, 0), // right tail top
    ['L', w - fx, Y(0.4297)], // right notch apex
    ['L', w, Y(0.75)],
    C(w * 0.9175, 0.7917, cR + k, 0.8229, cR, 0.8437), // panel bottom-right
    ['L', cR, Y(0.9688)],
    C(cx + k, 1.0104, cx - k, 1.0104, cL, 0.9688), // panel bottom edge (bowed)
    ['L', cL, Y(0.8437)],
    C(cL - k, 0.8229, w * 0.0825, 0.7917, 0, 0.75), // panel bottom-left
    ['L', fx, Y(0.4297)], // left notch apex
    ['Z'],
  ]
  const facet: PathCmd[] = [
    ['M', cL + fx, Y(0.2421)],
    ['L', cL + fx, Y(0.1173)],
    ['L', cL, Y(0.2188)],
    C(cx - k, 0.2604, cx + k, 0.2604, cR, 0.2188),
    ['L', cR - fx, Y(0.1173)],
    ['L', cR - fx, Y(0.2421)],
    C(cx + k, 0.2525, cx - k, 0.2525, cL + fx, 0.2421),
    ['Z'],
  ]
  return { path, shades: [{ path: facet, k: 0.8 }], textRect: inset(w, h, 0.3), width: w, height: h }
}

/** Mirror a command list about the vertical line x = `w`/2 → x ↦ w − x. */
function mirrorX(cmds: PathCmd[], w: number): PathCmd[] {
  return cmds.map((c): PathCmd => {
    if (c[0] === 'Z') return ['Z']
    if (c[0] === 'A') return ['A', c[1], c[2], c[3], c[4], (c[5] ? 0 : 1) as 0 | 1, w - (c[6] as number), c[7]]
    if (c[0] === 'C') return ['C', w - c[1], c[2], w - c[3], c[4], w - c[5], c[6]]
    return [c[0], w - (c[1] as number), c[2]] as PathCmd
  })
}

/** Short circular arc sampled as a polyline (dodges A-flag sign bugs). */
function arcPts(cx: number, cy: number, r: number, a0: number, a1: number, n = 6): [number, number][] {
  const out: [number, number][] = []
  for (let k = 0; k <= n; k++) {
    const a = a0 + (a1 - a0) * (k / n)
    out.push([cx + r * Math.cos(a), cy + r * Math.sin(a)])
  }
  return out
}

/** A solid `[` (or `]` when `right`). DrawingML `leftBracket` given a solid fill
 *  renders as the whole frame with just the two corners on the spine side
 *  rounded; `adj` (≈0.083·ss) is that radius. */
function bracketPath(w: number, h: number, right: boolean, adj: number): PathCmd[] {
  const r = Math.max(0, Math.min(adj, 0.5)) * Math.min(w, h)
  const R: CornerSpec = { profile: 'arc', radius: r }
  const S: CornerSpec = { profile: 'arc', radius: 0 }
  const corners: Corners4 = right ? [S, R, R, S] : [R, S, S, R]
  return emitRoundedRectPath(w, h, corners)
}

/** A solid `{` (or `}` when `right`). A solid bar filling the half nearest the
 *  straight edge, its two open-side corners rounded (`adj1` ≈ 0.083·ss), with a
 *  triangular pinch pointing out at height `adj2` (default mid). */
function bracePath(w: number, h: number, right: boolean, adj1: number, adj2: number): PathCmd[] {
  const t = w * 0.5 // bar thickness — DrawingML brace segments sit at wd2
  const cr = Math.min(Math.max(0, adj1) * Math.min(w, h), t, h * 0.28)
  const yp = Math.min(Math.max(h * adj2, cr * 2), h - cr * 2)
  const pts: [number, number][] = [
    [w, 0],
    [t + cr, 0],
    ...arcPts(t + cr, cr, cr, -Math.PI / 2, -Math.PI, 5), // top open-side corner
    [t, yp - cr],
    [0, yp], // pinch tip
    [t, yp + cr],
    [t, h - cr],
    ...arcPts(t + cr, h - cr, cr, Math.PI, Math.PI / 2, 5), // bottom open-side corner
    [w, h],
  ]
  const cmds = poly(pts)
  return right ? mirrorX(cmds, w) : cmds
}

function circlePath(cx: number, cy: number, r: number, rev = false): PathCmd[] {
  const s: 0 | 1 = rev ? 0 : 1
  return [
    ['M', cx - r, cy],
    ['A', r, r, 0, 1, s, cx + r, cy],
    ['A', r, r, 0, 1, s, cx - r, cy],
    ['Z'],
  ]
}

const rectShape = (i: PresetInput): RawShape => ({
  path: poly([[0, 0], [i.w, 0], [i.w, i.h], [0, i.h]]),
  textRect: full(i.w, i.h),
  width: i.w,
  height: i.h,
})

const ellipseShape = (i: PresetInput): RawShape => {
  const rx = i.w / 2
  const ry = i.h / 2
  return {
    ir: { kind: 'ellipse', w: i.w, h: i.h },
    path: [
      ['M', 0, ry],
      ['A', rx, ry, 0, 1, 1, i.w, ry],
      ['A', rx, ry, 0, 1, 1, 0, ry],
      ['Z'],
    ],
    textRect: inset(i.w, i.h, 0.146447),
    width: i.w,
    height: i.h,
  }
}

/** A 3-D cylinder — `v` vertical (can), `h` horizontal (drum). */
function cylinderShape(i: PresetInput, dir: 'v' | 'h'): RawShape {
  const { w, h } = i
  // DrawingML `can`: the cap ellipse's half-height is `ss·adj/2` (adj default
  // 25000 → 0.25), measured on the shorter side — not on `h`.
  const e0 = (Math.min(w, h) * adjOr(i.adj, 0, 0.25)) / 2
  if (dir === 'v') {
    const e = e0 // top/bottom ellipse half-height
    return {
      // silhouette only — the visible front rim goes in `shades` so its winding
      // never cancels the fill.
      path: [
        ['M', 0, e],
        ['A', w / 2, e, 0, 0, 1, w, e], // over the top → y = 0
        ['L', w, h - e],
        ['A', w / 2, e, 0, 0, 1, 0, h - e], // under the bottom → y = h
        ['Z'],
      ] as PathCmd[],
      shades: [
        { path: [['M', 0, e], ['A', w / 2, e, 0, 0, 1, w, e], ['A', w / 2, e, 0, 0, 0, 0, e], ['Z']], k: 1.4 }, // lighten
      ],
      textRect: { x: 0, y: e * 2, w, h: h - e * 3 },
      width: w,
      height: h,
    }
  }
  const e = e0
  return {
    path: [
      ['M', e, 0],
      ['A', e, h / 2, 0, 0, 0, e, h],
      ['L', w - e, h],
      ['A', e, h / 2, 0, 0, 1, w - e, 0],
      ['Z'],
      ['M', w - e, 0],
      ['A', e, h / 2, 0, 0, 0, w - e, h],
    ] as PathCmd[],
    textRect: { x: e * 2, y: 0, w: w - e * 3, h },
    width: w,
    height: h,
  }
}

/** An irregular star-burst seal — `n` points, radii jitter by a seeded LCG. */
// DrawingML `irregularSeal1` / `irregularSeal2` are fixed vertex lists, not
// parametric — these are the spec polygons (unit box), read off a PowerPoint
// export. 24 and 28 vertices, apex up.
const SEAL1_PTS: [number, number][] = [
  [0.5, 0.2685], [0.6723, 0], [0.6553, 0.2465], [0.8509, 0.2063], [0.7732, 0.3387],
  [0.9767, 0.3767], [0.8151, 0.485], [1, 0.6153], [0.7795, 0.5992], [0.84, 0.8377],
  [0.6491, 0.6693], [0.6133, 0.9138], [0.4876, 0.6914], [0.3928, 1], [0.3572, 0.7235],
  [0.2205, 0.8156], [0.2624, 0.6452], [0.0062, 0.6753], [0.1723, 0.5451], [0, 0.3988],
  [0.2142, 0.3526], [0.0171, 0.1063], [0.3385, 0.2926], [0.3867, 0.1063],
]
const SEAL2_PTS: [number, number][] = [
  [0.5306, 0.201], [0.6847, 0], [0.6725, 0.2675], [0.8337, 0.1469], [0.7583, 0.3024],
  [1, 0.3076], [0.7863, 0.4353], [0.8458, 0.5227], [0.7583, 0.5699], [0.8739, 0.7237],
  [0.6778, 0.6644], [0.6918, 0.8042], [0.5639, 0.7377], [0.5376, 0.8723], [0.457, 0.8042],
  [0.4028, 0.9126], [0.3485, 0.8391], [0.2276, 1], [0.2225, 0.8444], [0.0595, 0.8252],
  [0.1542, 0.7116], [0, 0.5962], [0.1822, 0.5367], [0.0543, 0.3829], [0.2487, 0.3619],
  [0.2084, 0.1678], [0.3958, 0.2955], [0.4501, 0.0874],
]

function sealShape(i: PresetInput, pts: [number, number][]): RawShape {
  return {
    path: poly(pts.map(([x, y]): [number, number] => [x * i.w, y * i.h])),
    textRect: inset(i.w, i.h, 0.3),
    width: i.w,
    height: i.h,
  }
}

/** A sharp-cornered action-button frame with shaded glyph regions (each polygon
 *  in 0..1 box coords, `k` = fill-lightness multiplier). */
function actionButton(i: PresetInput, glyphs: { pts: [number, number][]; k: number }[]): RawShape {
  const frame = rectFamily(i, [0, 0, 0, 0])
  const shades = glyphs.map((gl) => ({
    path: poly(gl.pts.map(([x, y]): [number, number] => [x * i.w, y * i.h])),
    k: gl.k,
  }))
  return {
    path: frame.path,
    shades,
    textRect: inset(i.w, i.h, 0.2),
    width: i.w,
    height: i.h,
  }
}

/** Rect-family with one corner profile on every corner (used by `plaque`). */
function rectFamilyProfile(i: PresetInput, frac: number, profile: 'scoop' | 'arc' | 'snip'): RawShape {
  const r = frac * Math.min(i.w, i.h)
  const corners = uniformCorners({ profile, radius: r })
  return { path: emitRoundedRectPath(i.w, i.h, corners), textRect: full(i.w, i.h), width: i.w, height: i.h }
}

/** The 12 vertices of a plus sign with arm thickness `k` (fraction of the box). */
function plusPts(w: number, h: number, k: number): [number, number][] {
  const ax = w * k
  const ay = h * k
  return [
    [ax, 0], [w - ax, 0], [w - ax, ay], [w, ay],
    [w, h - ay], [w - ax, h - ay], [w - ax, h], [ax, h],
    [ax, h - ay], [0, h - ay], [0, ay], [ax, ay],
  ]
}

/** Rotate points `deg` about the box centre, then scale to refill `w × h`. */
function rotateFit(pts: [number, number][], w: number, h: number, deg: number): [number, number][] {
  const rad = (deg * Math.PI) / 180
  const c = Math.cos(rad)
  const s = Math.sin(rad)
  const r = pts.map(([x, y]): [number, number] => {
    const dx = x - w / 2
    const dy = y - h / 2
    return [dx * c - dy * s, dx * s + dy * c]
  })
  const xs = r.map((p) => p[0])
  const ys = r.map((p) => p[1])
  const x0 = Math.min(...xs)
  const y0 = Math.min(...ys)
  const sx = w / (Math.max(...xs) - x0)
  const sy = h / (Math.max(...ys) - y0)
  return r.map(([x, y]): [number, number] => [(x - x0) * sx, (y - y0) * sy])
}

/** Rotate points `deg` about the box centre, uniformly scale to fit, re-centre. */
function rotateScale(pts: [number, number][], w: number, h: number, deg: number): [number, number][] {
  const rad = (deg * Math.PI) / 180
  const c = Math.cos(rad)
  const s = Math.sin(rad)
  const r = pts.map(([x, y]): [number, number] => {
    const dx = x - w / 2
    const dy = y - h / 2
    return [dx * c - dy * s, dx * s + dy * c]
  })
  const xs = r.map((p) => p[0])
  const ys = r.map((p) => p[1])
  const k = Math.min(w / (Math.max(...xs) - Math.min(...xs)), h / (Math.max(...ys) - Math.min(...ys)))
  return r.map(([x, y]): [number, number] => [x * k + w / 2, y * k + h / 2])
}

function regularPolygon(i: PresetInput, sides: number, startAngle = -Math.PI / 2): RawShape {
  const raw: [number, number][] = []
  for (let k = 0; k < sides; k++) {
    const a = startAngle + (k / sides) * Math.PI * 2
    raw.push([Math.cos(a), Math.sin(a)])
  }
  // PowerPoint's polygon presets fill their bounding box — stretch the unit
  // polygon so its extents land exactly on [0,w] × [0,h].
  const xs = raw.map((p) => p[0])
  const ys = raw.map((p) => p[1])
  const x0 = Math.min(...xs)
  const y0 = Math.min(...ys)
  const sx = i.w / (Math.max(...xs) - x0)
  const sy = i.h / (Math.max(...ys) - y0)
  const pts = raw.map(([x, y]): [number, number] => [(x - x0) * sx, (y - y0) * sy])
  return { ...polyR(i.w, i.h, pts), textRect: inset(i.w, i.h, 0.2), width: i.w, height: i.h }
}

/**
 * Point on an axis-aligned ellipse at a DrawingML *visual* angle — the
 * direction of the ray from the centre (radians, +x origin, clockwise), which
 * on a non-circular ellipse is not the ellipse parameter.
 */
function ellipsePt(cx: number, cy: number, rx: number, ry: number, a: number): Pt {
  const t = Math.atan2(rx * Math.sin(a), ry * Math.cos(a))
  return { x: cx + rx * Math.cos(t), y: cy + ry * Math.sin(t) }
}

/** Elliptical arc from visual angle `a0` over `sweep` (> 0 = clockwise), pen already at its start. */
function ellipseArc(cx: number, cy: number, rx: number, ry: number, a0: number, sweep: number): PathCmd[] {
  const n = Math.max(1, Math.ceil(Math.abs(sweep) / (Math.PI / 2) - 1e-9))
  const out: PathCmd[] = []
  for (let k = 1; k <= n; k++) {
    const p = ellipsePt(cx, cy, rx, ry, a0 + (sweep * k) / n)
    out.push(['A', rx, ry, 0, 0, sweep > 0 ? 1 : 0, p.x, p.y])
  }
  return out
}

/**
 * The arc family (`pie` / `chord` / `donut` / `blockArc`) in a non-square box:
 * DrawingML inscribes an ELLIPSE (`wd2` × `hd2`), and a ring's thickness `dr`
 * is the same on both axes (inner radii `wd2 − dr`, `hd2 − dr`). `start` is
 * 0 = 12 o'clock, clockwise, like `annularSector`.
 */
function ellipseSector(
  i: PresetInput,
  kind: 'pie' | 'chord' | 'ring',
  start: number,
  sweep: number,
  dr = 0,
): PathCmd[] {
  const cx = i.w / 2
  const cy = i.h / 2
  const a0 = start - Math.PI / 2
  const p0 = ellipsePt(cx, cy, cx, cy, a0)
  const outer: PathCmd[] = [['M', p0.x, p0.y], ...ellipseArc(cx, cy, cx, cy, a0, sweep)]
  if (kind === 'chord') return [...outer, ['Z']]
  if (kind === 'pie') return [...outer, ['L', cx, cy], ['Z']]
  const rx = cx - dr
  const ry = cy - dr
  if (rx <= 1e-6 || ry <= 1e-6) return [...outer, ['L', cx, cy], ['Z']]
  const q = ellipsePt(cx, cy, rx, ry, a0 + sweep)
  const full = sweep >= Math.PI * 2 - 1e-6
  return [
    ...outer,
    full ? ['Z'] : ['L', q.x, q.y],
    ...(full ? ([['M', q.x, q.y]] as PathCmd[]) : []),
    ...ellipseArc(cx, cy, rx, ry, a0 + sweep, -sweep),
    ['Z'],
  ] as PathCmd[]
}

function star(i: PresetInput, points: number, innerRatio: number): RawShape {
  const raw: [number, number][] = []
  for (let k = 0; k < points * 2; k++) {
    const a = -Math.PI / 2 + (k / (points * 2)) * Math.PI * 2
    const rr = k % 2 === 0 ? 1 : innerRatio
    raw.push([rr * Math.cos(a), rr * Math.sin(a)])
  }
  // fill the bounding box (PowerPoint's star presets do)
  const xs = raw.map((p) => p[0])
  const ys = raw.map((p) => p[1])
  const x0 = Math.min(...xs)
  const y0 = Math.min(...ys)
  const sx = i.w / (Math.max(...xs) - x0)
  const sy = i.h / (Math.max(...ys) - y0)
  const pts = raw.map(([x, y]): [number, number] => [(x - x0) * sx, (y - y0) * sy])
  return { ...polyR(i.w, i.h, pts), textRect: inset(i.w, i.h, 0.28), width: i.w, height: i.h }
}

function arrow(i: PresetInput, dir: 'right' | 'left' | 'up' | 'down'): RawShape {
  const { w, h } = i
  const ss = Math.min(w, h)
  const shaftFrac = adjOr(i.adj, 0, 0.5) // shaft thickness / cross axis
  const headFrac = adjOr(i.adj, 1, 0.5) // head length / min(w,h) (DrawingML `*/ ss adj`)
  const horizontal = dir === 'right' || dir === 'left'
  const L = horizontal ? w : h // length axis
  const T = horizontal ? h : w // thickness axis
  const th = T * shaftFrac
  const t0 = (T - th) / 2
  const headLen = Math.min(headFrac * ss, L)
  const neck = L - headLen
  // built along +L with the tip at (L, T/2)
  const built: [number, number][] = [
    [0, t0],
    [neck, t0],
    [neck, 0],
    [L, T / 2],
    [neck, T],
    [neck, T - t0],
    [0, T - t0],
  ]
  const map = ([l, t]: [number, number]): [number, number] => {
    if (dir === 'right') return [l, t]
    if (dir === 'left') return [w - l, t]
    if (dir === 'down') return [t, l]
    return [t, h - l] // up
  }
  return {
    ...polyR(w, h, built.map(map)),
    textRect: inset(w, h, 0.15, 0.25),
    width: w,
    height: h,
  }
}

/**
 * Recover a `Shape` node from a builder that only returned `PathCmd[]`. For a
 * straight-edged path this is a lossless unwrap (M/L → points), done once here
 * rather than re-analysed in every render target:
 *
 *   1 contour, no curves    → `polygon`
 *   ≥2 contours, no curves   → `group` of polygons (`evenodd`)
 *   any `C` / `A`            → `path` (opaque)
 */
function irFromPath(cmds: PathCmd[], w: number, h: number): Shape {
  const contours = cmds.filter((c) => c[0] === 'M').length
  const curved = cmds.some((c) => c[0] === 'C' || c[0] === 'A')
  if (curved || contours === 0) return { kind: 'path', w, h, d: cmds }

  const rings: { x: number; y: number }[][] = []
  let cur: { x: number; y: number }[] = []
  for (const c of cmds) {
    if (c[0] === 'M') {
      if (cur.length) rings.push(cur)
      cur = [{ x: c[1], y: c[2] }]
    } else if (c[0] === 'L') {
      cur.push({ x: c[1], y: c[2] })
    } else if (c[0] === 'Z') {
      if (cur.length) rings.push(cur)
      cur = []
    }
  }
  if (cur.length) rings.push(cur)

  if (rings.length === 1) return { kind: 'polygon', w, h, points: rings[0] }
  return {
    kind: 'group',
    w,
    h,
    op: 'evenodd',
    parts: rings.map((pts) => ({ shape: { kind: 'polygon' as const, w, h, points: pts } })),
  }
}

/**
 * Presets evaluated from the ECMA-376 definition (`preset-defs-data.ts`)
 * instead of a hand-written builder — the standard's guide formulas give the
 * exact geometry at any box aspect and every adjust value. After editing this
 * list run `tsx packages/core/scripts/gen-preset-defs.ts`.
 */
export const DEF_DRIVEN: ReadonlySet<PresetName> = new Set<PresetName>([
  // inner lines (`fill="none"` paths) and adjust handles straight from the standard
  'flowChartPredefinedProcess',
  'flowChartInternalStorage',
  'callout1',
  'callout2',
  'callout3',
  'borderCallout1',
  'borderCallout2',
  'borderCallout3',
  'accentCallout1',
  'accentCallout2',
  'accentCallout3',
  'accentBorderCallout1',
  'accentBorderCallout2',
  'accentBorderCallout3',
  // definition-only presets: lines, connectors, the open arc
  'arc',
  'line',
  'straightConnector1',
  'bentConnector2',
  'bentConnector3',
  'bentConnector4',
  'bentConnector5',
  'curvedConnector2',
  'curvedConnector3',
  'curvedConnector4',
  'curvedConnector5',
  // below 97 % against the PowerPoint export
  'actionButtonReturn',
  'actionButtonSound',
  'actionButtonHelp',
  'actionButtonMovie',
  'star24',
  'star32',
  'flowChartCollate',
  'flowChartSummingJunction',
  'frame',
  'funnel',
  'upArrow',
  'upDownArrow',
  'chartStar',
  'chartX',
  // default geometry already matched; adjust slots were ignored or mis-scaled
  'downArrowCallout',
  'leftArrowCallout',
  'rightArrowCallout',
  'upArrowCallout',
  'upDownArrowCallout',
  'ribbon',
  'ribbon2',
  'ellipseRibbon',
  'ellipseRibbon2',
  'doubleWave',
  'foldedCorner',
  'uturnArrow',
  'notchedRightArrow',
  // default geometry was off (tuned on square boxes only)
  'lineInv',
  'circularArrow',
  'leftCircularArrow',
  'leftRightCircularArrow',
  'curvedUpArrow',
  'curvedDownArrow',
  'swooshArrow',
  'curvedLeftArrow',
  'curvedRightArrow',
  'noSmoking',
  'mathMultiply',
  'sun',
  'gear9',
  'smileyFace',
  'gear6',
  'pieWedge',
  'teardrop',
  'leftUpArrow',
  'leftRightRibbon',
  'leftRightUpArrow',
  'mathPlus',
  'leftRightArrowCallout',
  'cloudCallout',
  'quadArrowCallout',
  'cloud',
  'mathEqual',
  'corner',
  'mathDivide',
  'flowChartOnlineStorage',
  'plus',
  'quadArrow',
  'flowChartOfflineStorage',
  'bentUpArrow',
  'heart',
  'halfFrame',
  'stripedRightArrow',
  'wave',
  'bentArrow',
  'leftBrace',
  'rightBrace',
  'flowChartMagneticDrum',
  'flowChartTerminator',
  'horizontalScroll',
  'flowChartInputOutput',
  'flowChartOffpageConnector',
  'mathNotEqual',
  'flowChartPreparation',
  'flowChartDelay',
  'flowChartMultidocument',
  'flowChartDocument',
  'verticalScroll',
  'leftBracket',
  'rightBracket',
  'bracePair',
  'lightningBolt',
  'flowChartMagneticDisk',
  'flowChartPunchedTape',
  'flowChartManualInput',
])

/**
 * How a public `adj[]` slot maps onto its DrawingML guide (verified against
 * PowerPoint by the parity corpus, `shapes/tests/powerpoint/reference.py`):
 * - `frac`   the guide fraction itself (×100000)
 * - `ang`    degrees, 0 = 12 o'clock, clockwise → 60000ths from 3 o'clock
 * - `half`   star inner / outer radius ratio; the guide stores half of it
 * - `hole`   donut hole radius / outer radius → ring thickness (1 − v) / 2
 * - `minus1` teardrop tip 1 (round) … 2 (corner) → guide 0 … 1
 */
type AdjKind = 'frac' | 'ang' | 'half' | 'hole' | 'minus1'

/**
 * How a public `adj[]` slot maps onto its DrawingML adjust guide: the five
 * kinds above, plus `deg` — an angle already in DrawingML degrees (0 = 3
 * o'clock, clockwise), stored ×60000 (the polar-handle angles of the presets
 * evaluated from their ECMA-376 definition).
 */
export type AdjGuideKind = AdjKind | 'deg'

/** One public `adj[]` slot of a preset: the `a:avLst` guide it writes and how. */
export interface PresetGuideSlot {
  /** Index in the public `adj[]`. */
  slot: number
  /** The adjust guide's name (`a:avLst/a:gd/@name`). */
  guide: string
  kind: AdjGuideKind
}

/** Raw guide value (OOXML units) → the public `adj[]` value of a slot of `kind` (the inverse of `adjToRaw`). */
function rawToAdj(kind: AdjGuideKind, raw: number): number {
  switch (kind) {
    case 'deg':
      return raw / 60000
    case 'ang':
      return (((raw / 60000 + 90) % 360) + 360) % 360
    case 'half':
      return (raw * 2) / 100000
    case 'hole':
      return 1 - (raw * 2) / 100000
    case 'minus1':
      return raw / 100000 + 1
    default:
      return raw / 100000
  }
}

function adjToRaw(kind: AdjGuideKind, v: number): number {
  switch (kind) {
    case 'deg':
      return v * 60000
    case 'ang':
      return ((((v - 90) % 360) + 360) % 360) * 60000
    case 'half':
      return (v / 2) * 100000
    case 'hole':
      return ((1 - v) / 2) * 100000
    case 'minus1':
      return (v - 1) * 100000
    default:
      return v * 100000
  }
}

/** `adj[]` slots whose public meaning is not the plain guide fraction. */
const DEF_ADJ_KIND: Partial<Record<PresetName, AdjKind[]>> = {
  star24: ['half'], // inner / outer radius ratio → guide stores half of it
  star32: ['half'],
  teardrop: ['minus1'], // 1 (round) … 2 (corner) → guide 0 … 1
}

/** DrawingML path fill mode → `shades[].k` lightness multiplier. */
const SHADE_K = { lighten: 1.4, lightenLess: 1.2, darken: 0.6, darkenLess: 0.8 } as const

/**
 * Public `adj[]` (0..1 fractions; degrees for angle slots — see `AdjKind`)
 * → the preset's DrawingML adjust guides by name, in raw OOXML units
 * (fractions ×100000, angles in 60000ths of a degree) — what `a:avLst/a:gd`
 * stores. The whole `avLst` is returned, in its order: slots not given in
 * `adj` carry their defaults — PowerPoint rejects a partial list for presets
 * with hidden guides (`hexagon` without `vf`, `star5` without `hf`/`vf`).
 * `undefined` for a name without a known guide mapping.
 */
export function presetAdjToOoxml(name: string, adj: readonly (number | null | undefined)[] | undefined): Record<string, number> | undefined {
  const raw = adjToGuides(name, adj)
  if (!raw) return undefined
  const def = (PRESET_DEFS as Record<string, (typeof PRESET_DEFS)[PresetName] | undefined>)[name]
  const all = { ...(def ? presetDefDefaults(def) : HAND_BUILT_AV[name]), ...raw }
  return Object.fromEntries(Object.entries(all).map(([k, v]) => [k, Math.round(v)]))
}

/**
 * The public `adj[]` slots of `name` and the `a:avLst` guides they write, in
 * slot order — `HAND_BUILT_GUIDES` for a hand-built preset, the definition's
 * `avLst` for one evaluated from ECMA-376. Hidden guides no slot drives
 * (`hexagon`'s `vf`, `star5`'s `hf` / `vf`) are not listed. `undefined` for a
 * name without a known mapping.
 */
export function presetGuideSlots(name: string): PresetGuideSlot[] | undefined {
  const def = (PRESET_DEFS as Record<string, (typeof PRESET_DEFS)[PresetName] | undefined>)[name]
  if (!def) return HAND_BUILT_GUIDES[name]?.map(([guide, kind], slot) => ({ slot, guide, kind }))
  const angular = new Set(def.ah.map((a) => (a.kind === 'polar' ? a.gdRefAng : undefined)))
  return def.av.map((g, slot) => ({
    slot,
    guide: g.name,
    kind: angular.has(g.name) ? ('deg' as const) : (DEF_ADJ_KIND[name as PresetName]?.[slot] ?? 'frac'),
  }))
}

/**
 * The inverse of {@link presetAdjToOoxml}: a preset's adjust guides by name,
 * raw OOXML units (what `a:avLst/a:gd/@fmla="val …"` holds) → its public
 * `adj[]` (0..1 fractions; degrees for angle slots — `presetAngleSlots`).
 * A slot whose guide is absent is `undefined` (the preset's default); guides
 * no slot drives are ignored. `undefined` for a name without a known mapping.
 */
export function presetAdjFromOoxml(name: string, guides: Readonly<Record<string, number>>): (number | undefined)[] | undefined {
  const slots = presetGuideSlots(name)
  if (!slots) return undefined
  const out: (number | undefined)[] = slots.map(({ guide, kind }) => {
    const raw = guides[guide]
    return raw == null || !Number.isFinite(raw) ? undefined : rawToAdj(kind, raw)
  })
  // trailing defaults carry nothing
  while (out.length && out[out.length - 1] === undefined) out.pop()
  return out
}

/**
 * The full `avLst` of each `HAND_BUILT_GUIDES` preset with its ECMA-376
 * defaults (raw units, `presetShapeDefinitions.xml`), hidden guides included.
 * Aliases carry the guides of the preset they are written as; `snipRect`
 * keeps its own default snip, not `octagon`'s 29289.
 */
const HAND_BUILT_AV: Record<string, Record<string, number>> = {
  roundRect: { adj: 16667 },
  round1Rect: { adj: 16667 },
  round2SameRect: { adj1: 16667, adj2: 0 },
  round2DiagRect: { adj1: 16667, adj2: 0 },
  snipRect: { adj: 16667 },
  snip1Rect: { adj: 16667 },
  snip2SameRect: { adj1: 16667, adj2: 0 },
  snip2DiagRect: { adj1: 0, adj2: 16667 },
  snipRoundRect: { adj1: 16667, adj2: 16667 },
  triangle: { adj: 50000 },
  parallelogram: { adj: 25000 },
  trapezoid: { adj: 25000 },
  nonIsoscelesTrapezoid: { adj1: 25000, adj2: 25000 },
  hexagon: { adj: 25000, vf: 115470 },
  octagon: { adj: 29289 },
  homePlate: { adj: 50000 },
  chevron: { adj: 50000 },
  plaque: { adj: 16667 },
  diagStripe: { adj: 50000 },
  cube: { adj: 25000 },
  cube2: { adj: 25000 },
  bevel: { adj: 12500 },
  moon: { adj: 50000 },
  mathMinus: { adj1: 23520 },
  bracketPair: { adj: 16667 },
  rightArrow: { adj1: 50000, adj2: 50000 },
  leftArrow: { adj1: 50000, adj2: 50000 },
  downArrow: { adj1: 50000, adj2: 50000 },
  leftRightArrow: { adj1: 50000, adj2: 50000 },
  wedgeRectCallout: { adj1: -20833, adj2: 62500 },
  wedgeEllipseCallout: { adj1: -20833, adj2: 62500 },
  wedgeRoundRectCallout: { adj1: -20833, adj2: 62500, adj3: 16667 },
  star4: { adj: 12500 },
  star5: { adj: 19098, hf: 105146, vf: 110557 },
  star6: { adj: 28868, hf: 115470 },
  star7: { adj: 34601, hf: 102572, vf: 105210 },
  star8: { adj: 37500 },
  star10: { adj: 42533, hf: 105146 },
  star12: { adj: 37500 },
  star16: { adj: 37500 },
  pie: { adj1: 0, adj2: 16200000 },
  chord: { adj1: 2700000, adj2: 16200000 },
  arc2: { adj1: 16200000, adj2: 0 },
  blockArc: { adj1: 10800000, adj2: 0, adj3: 25000 },
  donut: { adj: 25000 },
}

const frac = (...names: string[]): [string, AdjKind][] => names.map((n) => [n, 'frac'])
const starGuides: [string, AdjKind][] = [['adj', 'half']]

/**
 * Hand-built presets (no entry in `PRESET_DEFS`): each public `adj[]` slot →
 * its DrawingML guide name (the `a:avLst` of the preset's definition) and
 * conversion. Our alias presets (`snipRect`, `cube2`, `arc2`) use the guides
 * of the DrawingML preset they are written as (`octagon`, `cube`, `arc`).
 */
export const HAND_BUILT_GUIDES: Readonly<Record<string, readonly (readonly [guide: string, kind: AdjGuideKind])[]>> = {
  // rect family: corner guides as fractions of the short side
  roundRect: frac('adj'),
  round1Rect: frac('adj'),
  round2SameRect: frac('adj1', 'adj2'),
  round2DiagRect: frac('adj1', 'adj2'),
  snipRect: frac('adj'),
  snip1Rect: frac('adj'),
  snip2SameRect: frac('adj1', 'adj2'),
  snip2DiagRect: frac('adj1', 'adj2'),
  snipRoundRect: frac('adj1', 'adj2'),
  triangle: frac('adj'),
  parallelogram: frac('adj'),
  trapezoid: frac('adj'),
  nonIsoscelesTrapezoid: frac('adj1', 'adj2'),
  hexagon: frac('adj'),
  octagon: frac('adj'),
  homePlate: frac('adj'),
  chevron: frac('adj'),
  plaque: frac('adj'),
  diagStripe: frac('adj'),
  cube: frac('adj'),
  cube2: frac('adj'),
  bevel: frac('adj'),
  moon: frac('adj'),
  mathMinus: frac('adj1'),
  bracketPair: frac('adj'),
  rightArrow: frac('adj1', 'adj2'),
  leftArrow: frac('adj1', 'adj2'),
  downArrow: frac('adj1', 'adj2'),
  leftRightArrow: frac('adj1', 'adj2'),
  wedgeRectCallout: frac('adj1', 'adj2'),
  wedgeEllipseCallout: frac('adj1', 'adj2'),
  wedgeRoundRectCallout: frac('adj1', 'adj2', 'adj3'),
  star4: starGuides,
  star5: starGuides,
  star6: starGuides,
  star7: starGuides,
  star8: starGuides,
  star10: starGuides,
  star12: starGuides,
  star16: starGuides,
  pie: [['adj1', 'ang'], ['adj2', 'ang']],
  chord: [['adj1', 'ang'], ['adj2', 'ang']],
  arc2: [['adj1', 'ang'], ['adj2', 'ang']],
  blockArc: [['adj1', 'ang'], ['adj2', 'ang'], ['adj3', 'frac']],
  donut: [['adj', 'hole']],
}

/** `presetAdjToOoxml` without the integer rounding — what the evaluator itself consumes. */
function adjToGuides(name: string, adj: readonly (number | null | undefined)[] | undefined): Record<string, number> | undefined {
  const def = (PRESET_DEFS as Record<string, (typeof PRESET_DEFS)[PresetName] | undefined>)[name]
  if (!def) {
    const slots = HAND_BUILT_GUIDES[name]
    if (!slots) return undefined
    const out: Record<string, number> = {}
    slots.forEach(([g, kind], k) => {
      const v = adj?.[k]
      if (v != null && !Number.isNaN(v)) out[g] = adjToRaw(kind, v)
    })
    return out
  }
  // adj slots driven by a polar handle's angle are given in DEGREES (DrawingML
  // sense: +x origin, clockwise); every other slot is a 0..1 fraction
  const angular = new Set(def.ah.map((a) => (a.kind === 'polar' ? a.gdRefAng : undefined)))
  const out: Record<string, number> = {}
  def.av.forEach((g, k) => {
    const v = adj?.[k]
    if (v == null || Number.isNaN(v)) return
    out[g.name] = angular.has(g.name) ? v * 60000 : adjToRaw(DEF_ADJ_KIND[name as PresetName]?.[k] ?? 'frac', v)
  })
  return out
}

/**
 * Where a preset's angle `adj[]` slots are measured from (degrees, clockwise):
 * - `'drawingml'` — 0 = 3 o'clock (+x), the OOXML guide's own sense. Every
 *   preset evaluated from its ECMA-376 definition: `arc`, `circularArrow`,
 *   `leftCircularArrow`, `leftRightCircularArrow`, `mathNotEqual`.
 * - `'clock'` — 0 = 12 o'clock. The hand-built `pie`, `chord`, `blockArc` and
 *   the `arc2` alias (the generator adds the −90° on export).
 */
export type AdjAngleOrigin = 'drawingml' | 'clock'

/** The angle slots of `name`'s public `adj[]` (indices) and their origin; `[]` when it has none. */
export function presetAngleSlots(name: string): { slot: number; origin: AdjAngleOrigin }[] {
  const def = (PRESET_DEFS as Record<string, (typeof PRESET_DEFS)[PresetName] | undefined>)[name]
  if (def) {
    const angular = new Set(def.ah.map((a) => (a.kind === 'polar' ? a.gdRefAng : undefined)))
    return def.av.flatMap((g, slot) => (angular.has(g.name) ? [{ slot, origin: 'drawingml' as const }] : []))
  }
  return (HAND_BUILT_GUIDES[name] ?? []).flatMap(([, kind], slot) => (kind === 'ang' ? [{ slot, origin: 'clock' as const }] : []))
}

const norm360 = (v: number) => ((v % 360) + 360) % 360

/**
 * `adj[]` with every angle slot given in DrawingML degrees (0 = 3 o'clock,
 * clockwise — what `a:avLst` stores ÷ 60000) → the public `adj[]` `name`
 * expects. Non-angle slots and presets already in DrawingML degrees pass
 * through unchanged, so a caller can use ONE angle convention for every
 * preset: `adjFromDrawingMLAngles('blockArc', [180, 0, 0.25])` is the upper
 * half-ring, as `arc`'s `[180, 0]` is the upper half-arc.
 */
export function adjFromDrawingMLAngles<T extends number | null | undefined>(name: string, adj: readonly T[]): T[] {
  const out = [...adj]
  for (const { slot, origin } of presetAngleSlots(name)) {
    const v = out[slot]
    if (origin === 'clock' && typeof v === 'number' && Number.isFinite(v)) out[slot] = norm360(v + 90) as T
  }
  return out
}

/** The inverse of {@link adjFromDrawingMLAngles}: a preset's public `adj[]` → angle slots in DrawingML degrees. */
export function adjToDrawingMLAngles<T extends number | null | undefined>(name: string, adj: readonly T[]): T[] {
  const out = [...adj]
  for (const { slot, origin } of presetAngleSlots(name)) {
    const v = out[slot]
    if (origin === 'clock' && typeof v === 'number' && Number.isFinite(v)) out[slot] = norm360(v - 90) as T
  }
  return out
}

/**
 * DrawingML path list (`a:pathLst`, each path with its `@fill` / `@stroke`)
 * → the painted parts of a shape: `norm` paths are the silhouette, `none`
 * paths stroke-only `details`, `lighten*` / `darken*` paths `shades`. Shared
 * by the evaluated presets and by `custGeom` (shapes' `custom`).
 */
export function paintPaths(
  paths: readonly EvaluatedPath[],
): Pick<ResolvedShape, 'path' | 'shades' | 'details' | 'paint'> {
  const norm = paths.filter((p) => p.fill === 'norm')
  const details = paths.filter((p) => p.fill === 'none').flatMap((p) => p.path)
  const shades = paths
    .filter((p) => p.fill !== 'norm' && p.fill !== 'none')
    .map((p) => ({
      path: p.path,
      k: SHADE_K[p.fill as keyof typeof SHADE_K],
      ...(p.stroke ? {} : { stroke: false as const }),
    }))
  // a definition with no filled path (`line`, the connectors) is its stroke
  const path = norm.length ? norm.flatMap((p) => p.path) : details
  const paint = !norm.length
    ? { fill: false as const }
    : details.length && norm.every((p) => !p.stroke)
      ? { stroke: false as const }
      : undefined
  return {
    path,
    ...(shades.length ? { shades } : {}),
    ...(norm.length && details.length ? { details } : {}),
    ...(paint ? { paint } : {}),
  }
}

function fromDef(name: PresetName, inp: PresetInput): RawShape {
  const def = PRESET_DEFS[name]
  const adj = adjToGuides(name, inp.adj) ?? {}
  const ev = evalPresetDef(def, { w: inp.w, h: inp.h, adj })
  return { ...paintPaths(ev.paths), textRect: ev.textRect, width: inp.w, height: inp.h }
}

export function resolvePreset(name: PresetName, inp: PresetInput): ResolvedShape {
  if (DEF_DRIVEN.has(name)) {
    const r = fromDef(name, inp)
    return { ir: irFromPath(r.path, r.width, r.height), ...r } as ResolvedShape
  }
  const b = BUILDERS[name]
  if (!b) throw new Error(`unknown preset: ${name}`)
  const r = b(inp)
  const ir: Shape = r.ir ?? irFromPath(r.path, r.width, r.height)
  return { ir, path: r.path, textRect: r.textRect, width: r.width, height: r.height, shades: r.shades, details: r.details, paint: r.paint }
}

/**
 * True painted bounds of a preset — the nominal `w×h` box unioned with the
 * geometry's own bounding box. For most presets this is just `{0,0,w,h}`, but a
 * few (the line callouts, `cloudCallout`) deliberately draw a leader / tail
 * OUTSIDE that box; this is what a layout engine must reserve space for and what
 * a raster crop must cover to capture the whole shape.
 */
export function presetVisualBox(name: PresetName, inp: PresetInput): Box {
  const { path, details } = resolvePreset(name, inp)
  // stroke-only details count: a line callout's leader is one
  const p = pathBBox(details?.length ? [...path, ...details] : path)
  const x = Math.min(0, p.x)
  const y = Math.min(0, p.y)
  return { x, y, w: Math.max(inp.w, p.x + p.w) - x, h: Math.max(inp.h, p.y + p.h) - y }
}

const BUILDERS = {
  ...HAND_BUILDERS,
  ...Object.fromEntries(DEF_ONLY.map((n) => [n, (i: PresetInput) => fromDef(n, i)])),
} as Record<PresetName, Builder>

export const PRESET_NAMES = Object.keys(BUILDERS) as PresetName[]
