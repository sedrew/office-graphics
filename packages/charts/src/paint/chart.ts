/**
 * paint/chart.ts — top-level paint pass.
 *
 * Order: measure title → measure legend (region below the title) → measure axis
 * gutters → `partition` carves the box → build scales → gridlines → [marks: M4]
 * → axes → title → legend. Draws against `Surface` only.
 */
import type { Box } from '@office-graphics/core/geometry/types.js'
import { partition } from '@office-graphics/core/geometry/partition.js'
import { linearScale, logScale, bandScale } from '@office-graphics/core/geometry/scale.js'
import type { MeasureText, MeasuredText } from '../measure/text.js'
import type { Paint, Stroke, Surface } from '../surface/types.js'
import type { ChartModel } from '../resolve.js'
import { layoutLegend, drawLegend, type LegendLayout } from './parts/legend.js'
import { drawGridlines } from './parts/gridlines.js'
import {
  layoutValueAxis,
  drawValueAxis,
  layoutCategoryAxis,
  wrapRotatedCategoryLabels,
  drawCategoryAxis,
  layoutValueAxisH,
  drawValueAxisH,
  layoutCategoryAxisV,
  drawCategoryAxisV,
  type ValueAxisLayout,
  type CategoryAxisLayout,
  type AxisPlace,
  titleBand,
} from './parts/axis.js'
import { drawBars } from './marks/bar.js'
import { drawBarLabels, drawPointLabels, type LabelPos, type LabelSpec, type PointLabelPos, type BarLabelBox } from './parts/data-labels.js'
import { pointDl, anyLabels, labelText, type LabelFacts } from './parts/label-content.js'
import { labelFont, labelExtras } from './parts/label-look.js'
import { resolveFill, resolveLine, trendStroke, errStroke, SERIES_LINE_WIDTH } from '../resolve.js'
import { drawTrendlines, drawErrorBars } from './parts/trend-draw.js'
import type { BarRect } from '@office-graphics/core/geometry/band.js'
import { makeFormatter } from '../format.js'
import type { DataLabels } from '../spec.js'
import { drawPie } from './marks/pie.js'
import { drawPie3D } from './marks/pie3d.js'
import { drawBar3D } from './marks/bar3d.js'
import { drawArea3D } from './marks/area3d.js'
import { drawOfPie } from './marks/ofpie.js'
import { KEY, KEY_INSET } from './parts/legend.js'
import { drawSurface } from './marks/surface.js'
import { drawLine, type MarkerStyle } from './marks/line.js'
import { drawArea } from './marks/area.js'
import { drawScatter, type ScatterSeriesDraw } from './marks/scatter.js'
import { drawRadar } from './marks/radar.js'
import { drawRadarGrid, drawRadarAxis } from './parts/radar-grid.js'
import { radarGeometry } from '@office-graphics/core/geometry/radar.js'
import { DEFAULTS } from '../spec.js'
import { autoMarker } from '../markers.js'
import type { Pt } from '@office-graphics/core/geometry/types.js'
import type { ChartTheme } from '../theme.js'
import { resolveColor, hex, seriesColor } from '../theme.js'
import { fontLineHeight, titleLine } from '../font-metrics.js'
import { scoped, point, background, withSeriesBase } from './anim.js'
import type { ResolvedSeries, ResolvedPlot } from '../resolve.js'
import type { ResolvedValueAxis, ResolvedCategoryAxis } from '../resolve-axes.js'
import type { LayoutDump } from '../debug.js'

export interface PaintCtx {
  measure: MeasureText
  width: number
  height: number
  /** When present, `paintChart` fills it with resolved geometry (debug mode). */
  dump?: LayoutDump
}

// Frame metrics measured on PowerPoint 16.93 (`tests/layout`), on top of the
/** The title box's side inset past its text, pt (measured). */
const TITLE_INSET = 3.6

/** A title / legend box (`c:spPr`): the outline is centred on the box edge, like the plot area's. */
function paintPartBox(surface: Surface, b: Box, look: { fill: Paint | null; stroke: Stroke | null }): void {
  surface.rect(b, { fill: look.fill ?? undefined, stroke: look.stroke ?? undefined })
}

// chartSpace padding (default 5): the title and the legend sit EDGE in from the
// chart edge, the plot (with its axis gutters) MARGIN in, and GAP separates
// title → plot and plot → legend.
const EDGE = 1
const MARGIN = 6
const GAP = 11

export function paintChart(model: ChartModel, surface: Surface, ctxIn: PaintCtx): void {
  // text that doesn't say bold / italic takes the chart's (`c:chartSpace/c:txPr`)
  const th = model.theme
  const ctx: PaintCtx =
    th.bold || th.italic
      ? {
          ...ctxIn,
          measure: (runs, o) =>
            ctxIn.measure(runs.map((r) => ({ ...r, bold: r.bold ?? th.bold, italic: r.italic ?? th.italic })), o),
        }
      : ctxIn
  // ── outer frame (the chart's own bounding box on the slide) ──
  const margin = model.frame?.margin ?? 0
  if (model.frame && (model.frame.fill || model.frame.stroke)) {
    const fw = model.frame.stroke?.width ?? 0
    const half = fw / 2
    background(surface, 'frame', () =>
      surface.rect(
        { x: half, y: half, w: ctx.width - fw, h: ctx.height - fw },
        { fill: model.frame!.fill ?? undefined, stroke: model.frame!.stroke ?? undefined, r: model.frame!.radius || undefined },
      ),
    )
  }

  const drawBox: Box = { x: margin, y: margin, w: ctx.width - 2 * margin, h: ctx.height - 2 * margin }
  labelWrap = ctx.width / 5 - 6 // a fifth of the chart, less the label's 3 pt side insets
  chartSize = { w: ctx.width, h: ctx.height }
  overMax = model.showDLblsOverMax
  labelBounds = drawBox
  const borderW = model.chartSpace.stroke?.width ?? 0
  const PAD = model.chartSpace.padding

  const contentX = drawBox.x + borderW + PAD
  const contentY = drawBox.y + borderW + PAD
  const contentW = drawBox.w - 2 * (borderW + PAD)
  const contentH = drawBox.h - 2 * (borderW + PAD)

  // ── title ──────────────────────────────────────────────
  let titleHeight = 0
  let titleMeasured: MeasuredText | null = null
  let titleAt: Pt | null = null
  let titleTight: Box | null = null
  let titleBottom = drawBox.y
  if (model.title) {
    titleMeasured = ctx.measure(model.title.runs, {
      maxWidth: contentW,
      align: model.title.align,
      wrap: true,
    })
    // several lines: a block as wide as its longest line, the lines aligned
    // inside it by `a:pPr/@algn` (centred by default), the block placed as usual
    if (titleMeasured.lines > 1) {
      const natural = ctx.measure(model.title.runs, { maxWidth: contentW, wrap: true })
      titleMeasured = ctx.measure(model.title.runs, { maxWidth: natural.w + 0.01, align: model.title.paraAlign ?? 'c', wrap: true })
    }
    // a band of one title line + 3 pt, each extra line adding a line (`titleLine`:
    // ascent + descent + line gap of the font; Unifont 1.3·fontSize)
    const fs = model.title.runs[0]?.fontSize ?? DEFAULTS.titleFontSize
    const band = titleBand(fs, model.title!.runs[0]?.fontFamily) + (titleMeasured.lines - 1) * titleLine(model.title!.runs[0]?.fontFamily) * fs
    if (model.title.layout) {
      const tl = model.title.layout
      // factor: offsets from the automatic spot (centred, at the top)
      const tx = tl.xMode === 'factor' ? contentX + (contentW - titleMeasured.w) / 2 + tl.x * drawBox.w : drawBox.x + tl.x * drawBox.w
      const ty = tl.yMode === 'factor' ? contentY + EDGE + tl.y * drawBox.h : drawBox.y + tl.y * drawBox.h
      // a manually placed title still occupies its band; the plot starts GAP below it
      titleBottom = ty + band
      titleAt = { x: tx, y: ty + (band - titleMeasured.h) / 2 }
      titleHeight = titleBottom + GAP - (contentY + MARGIN)
    } else {
      const top = contentY + EDGE
      const tw = titleMeasured.w
      const tx =
        model.title.align === 'l' ? contentX + EDGE : model.title.align === 'r' ? contentX + contentW - EDGE - tw : contentX + (contentW - tw) / 2
      titleTight = { x: tx, y: top, w: tw, h: band }
      titleBottom = top + band
      // `partition` starts the plot MARGIN in; make the title strip end GAP above it
      titleHeight = EDGE + band + GAP - MARGIN
    }
    // overlay: the title draws where it would, the plot keeps the top
    if (model.title.overlay) titleHeight = 0
  }

  // ── legend ─────────────────────────────────────────────
  let legendLayout: LegendLayout | null = null
  if (model.legend && model.legend.entries.length) {
    const region: Box = { x: contentX, y: contentY + titleHeight, w: contentW, h: contentH - titleHeight }
    legendLayout = layoutLegend(model.legend.entries, model.legend.pos, region, ctx.measure, model.theme, model.legend.font)
  }

  // ── axis gutters ──────────────────────────────────────
  const horizontalBars = model.bar?.barDir === 'bar' && model.plotKind === 'bar'
  // cartesian column bar/line/area: value=left, category=bottom
  const va: ValueAxisLayout | null =
    model.axes.value && !horizontalBars
      ? layoutValueAxis(model.axes.value, ctx.measure, model.theme)
      : null
  let ca: CategoryAxisLayout | null =
    model.axes.category && !horizontalBars
      ? layoutCategoryAxis(model.axes.category, ctx.measure, model.theme)
      : null
  // horizontal bars: value=bottom, category=left
  const vah =
    model.axes.value && horizontalBars
      ? layoutValueAxisH(model.axes.value, ctx.measure, model.theme)
      : null
  const cav =
    model.axes.category && horizontalBars
      ? layoutCategoryAxisV(model.axes.category, ctx.measure, model.theme)
      : null
  // combo: secondary value axis on the right
  const v2 =
    model.axes.value2 && !horizontalBars
      ? layoutValueAxis(model.axes.value2, ctx.measure, model.theme)
      : null
  // scatter/bubble: two value axes
  const sy = model.axes.xy ? layoutValueAxis(model.axes.xy.y, ctx.measure, model.theme) : null
  const sx = model.axes.xy ? layoutValueAxisH(model.axes.xy.x, ctx.measure, model.theme) : null

  // A label centred ON the plot's right edge overhangs it by half its width:
  // the last value label of a horizontal value axis, or the last category of a
  // point-anchored (`midCat`) category axis. PowerPoint reserves that half.
  const lastHalf = (l?: { labels: MeasuredText[] } | null) => (l?.labels.length ? l.labels[l.labels.length - 1].w / 2 : 0)
  const overhang0 = horizontalBars
    ? lastHalf(vah)
    : sx
      ? lastHalf(sx)
      : ca && model.axes.category?.crossBetween !== 'between'
        ? lastHalf(ca)
        : 0
  // a 3-D series axis (a row per series: standard columns / areas, lines) has its
  // names right of the cube: PowerPoint reserves the widest + 1.5 pt there, in
  // place of the overhang (survey probe: "2026" at 12 pt → 367.5 = 393 − 25.5)
  const t3 = model.threeD
  const rp0 = model.plots[0]
  const seriesAxis =
    !!t3 &&
    !!rp0 &&
    rp0.series.length > 1 &&
    model.axes.category?.labelPos !== 'none' &&
    (t3.kind === 'line' || (t3.kind === 'bar' ? rp0.bar?.grouping === 'standard' : rp0.area?.grouping === 'standard'))
  const overhang = seriesAxis
    ? Math.max(overhang0, ...rp0.series.map((s) => ctx.measure([{ text: s.name, ...model.axes.category!.tickLabel }]).w + 1.5))
    : overhang0

  const vAxis = !horizontalBars ? (model.axes.value ?? model.axes.xy?.y) : null
  const vAxisFs =
    vAxis && vAxis.labelPos !== 'none'
      ? (vAxis.tickLabel?.fontSize ?? model.theme.fontSize ?? DEFAULTS.axisFontSize)
      : null

  // data table (column / line / area): a header column of series names beside
  // the plot, a row per series under it (measured: rows 1.29 × the font, the
  // header column = key + name + 3.2 pt, starting 5.5 pt in)
  const table = model.dTable && ca && !horizontalBars && model.plots.length ? model.dTable : null
  const tfs = table ? (table.font.fontSize ?? DEFAULTS.legendFontSize) : 0
  const tRow = 1.29 * tfs
  const tNames = table ? model.plots.flatMap((rp) => rp.series).map((s) => ctx.measure([{ text: s.name, ...table.font }])) : []
  const tHead = table ? (table.keys ? (KEY + 2 * KEY_INSET) * tfs : 3) + Math.max(0, ...tNames.map((m) => m.w)) + 3.2 : 0
  const tHeight = table ? (1 + tNames.length) * tRow : 0

  const manual = model.plotAreaLayout
  const lp = legendLayout && model.legend ? model.legend.pos : null
  // which side of the plot each axis' labels need room on (the crossings and
  // `c:tickLblPos` decide; labels next to an axis inside the plot need none)
  const colValue = !horizontalBars ? model.axes.value : null
  let colCat = !horizontalBars ? model.axes.category : null
  const vSide = colValue && colCat ? valueLabelSide(colValue, colCat) : 'l'
  const cSide = colValue && colCat ? categoryLabelSide(colCat, colValue) : 'b'
  const sideGutter = (l: { gutter: number; labelGutter: number } | null, side: string | null, want: string, dflt: string) =>
    !l ? 0 : side === want ? l.gutter : side === null && want === dflt ? l.gutter - l.labelGutter : 0
  const carve = (caL: CategoryAxisLayout | null, withGutters = false, noGutters = false) => partition({
    drawBox,
    borderWidth: borderW,
    padding: PAD + MARGIN,
    titleHeight,
    // the legend block sits EDGE from the chart edge, GAP from the plot
    legend:
      legendLayout && lp && !model.legend?.overlay
        ? { size: EDGE + legendLayout.size + GAP - MARGIN, pos: lp === 'tr' ? 'r' : lp }
        : null,
    // a manual plot box owns its own placement — don't also reserve gutters
    gutters: noGutters || (manual && !withGutters)
      ? undefined
      : {
          left: Math.max(sideGutter(va, vSide, 'l', 'l') + (sy?.gutter ?? 0) + (cav?.gutter ?? 0), table ? tHead + 5.5 : 0),
          right: Math.max(overhang, sideGutter(va, vSide, 'r', 'l') + (v2?.gutter ?? 0)),
          // the top label of a vertical value axis sticks up half its height;
          // PowerPoint absorbs 6 pt of that and reserves the rest
          // (half its LINE: ascent + descent of the label font × size — Unifont 1 em)
          top: Math.max(vAxisFs != null ? Math.max(0, (fontLineHeight(vAxis?.tickLabel?.fontFamily ?? model.theme.fontFamily) * vAxisFs) / 2 - 6) : 0, sideGutter(caL, cSide, 't', 'b')),
          // a data table sits 5 pt above the legend, not GAP (294.5 → 299.7 measured)
          bottom: (table ? tHeight + 5 - GAP : sideGutter(caL, cSide, 'b', 'b')) + (sx?.gutter ?? 0) + (vah?.gutter ?? 0),
        },
  })
  let { chartArea, plotArea: autoPlot } = carve(ca)
  // labels wider than their category's slot wrap onto more lines (PowerPoint)
  if (ca && colCat && !manual && !table && !colCat.labelRotation && colCat.categories.length) {
    // … to the room up to the next label (`c:tickLblSkip`, a date axis' major unit)
    const at = colCat.labelAt
    const every = at.length > 1 ? Math.min(...at.slice(1).map((v, k) => v - at[k])) : 1
    const step = (autoPlot.w / colCat.categories.length) * every
    if (at.some((i) => (ca!.labels[i]?.w ?? 0) > step)) {
      ca = layoutCategoryAxis(colCat, ctx.measure, model.theme, step)
      ;({ chartArea, plotArea: autoPlot } = carve(ca))
      // a word that still doesn't fit its slot: the labels turn −45° instead (PowerPoint)
      const step2 = (autoPlot.w / colCat.categories.length) * every
      if (colCat.autoRotate && at.some((i) => (ca!.labels[i]?.w ?? 0) > step2 + 0.5)) {
        colCat = { ...colCat, labelRotation: -45 }
        if (model.axes.category) model.axes.category = colCat
        ca = layoutCategoryAxis(colCat, ctx.measure, model.theme)
        ;({ chartArea, plotArea: autoPlot } = carve(ca))
      }
    }
  }
  // the legend's own box: flowed legends centre on the chart, stacked ones
  // centre between the title and the chart's bottom edge
  let legendBox: Box | null = null
  if (legendLayout && lp) {
    const { blockW, blockH } = legendLayout
    const cx = contentX + (contentW - blockW) / 2
    const cy = (titleBottom + drawBox.y + drawBox.h) / 2 - blockH / 2
    legendBox =
      lp === 'b'
        ? { x: cx, y: contentY + contentH - EDGE - blockH, w: blockW, h: blockH }
        : lp === 't'
          ? { x: cx, y: (titleTight ? titleBottom + GAP : contentY + EDGE), w: blockW, h: blockH }
          : lp === 'l'
            ? { x: contentX + EDGE, y: cy, w: blockW, h: blockH }
            : lp === 'tr'
              ? // the top-right corner, 6 pt below the title (29.72 = 2 + 21.72 + 6 measured)
                { x: contentX + contentW - EDGE - blockW, y: titleTight ? titleBottom + 6 : contentY + EDGE, w: blockW, h: blockH }
              : { x: contentX + contentW - EDGE - blockW, y: cy, w: blockW, h: blockH }
    // a manually placed legend (`c:manualLayout`): its own box; the plot still made room as for `pos`
    const ml = model.legend?.layout
    if (ml)
      legendBox = {
        // factor: offsets from the automatic box
        x: (ml.xMode === 'factor' ? legendBox.x : drawBox.x) + ml.x * drawBox.w,
        y: (ml.yMode === 'factor' ? legendBox.y : drawBox.y) + ml.y * drawBox.h,
        w: ml.w != null ? ml.w * drawBox.w : blockW,
        h: ml.h != null ? ml.h * drawBox.h : blockH,
      }
  }
  // `tr`: the plot also starts 5 pt below the corner legend (88.36 = 29.72 + 53.64 + 5 measured)
  if (lp === 'tr' && legendBox && !model.legend?.overlay && !model.legend?.layout) {
    const top = legendBox.y + legendBox.h + 5
    if (top > autoPlot.y) {
      autoPlot.h -= top - autoPlot.y
      autoPlot.y = top
    }
  }
  const titleBox: Box | null = titleTight
  // pie / doughnut: PowerPoint's plot area is the largest centred SQUARE
  // (a 3-D pie fills the whole plot rectangle — its disc is seen at an angle)
  const round = (model.plotKind === 'pie' || model.plotKind === 'doughnut') && !model.pie?.threeD && !model.pie?.ofPie
  // … shrunk by 1.15 when data labels sit outside the slices — regardless of how
  // long the labels are (464 → 403.3, 440.1 → 382.4, 496.4 → 431.6 measured).
  // Centre / inside-end labels leave it alone.
  const pdl = model.pie?.dLbls
  const pieLabels =
    !!pdl && !!(pdl.showVal || pdl.showPercent || pdl.showCatName || pdl.showSerName) && pdl.position !== 'ctr' && pdl.position !== 'inEnd'
  const side = Math.min(autoPlot.w, autoPlot.h) / (pieLabels && round ? 1.15 : 1)
  // radar: the same centred square, inset on every side for the category labels
  // (10.25 pt at 12 pt labels → 0.854·fontSize); the outer ring touches it
  const radarInset = model.radar ? 0.854 * (model.theme.fontSize ?? DEFAULTS.axisFontSize) : 0
  const rSide = Math.max(0, Math.min(autoPlot.w, autoPlot.h) - 2 * radarInset)
  const radarPlot: Box = { x: autoPlot.x + (autoPlot.w - rSide) / 2, y: autoPlot.y + (autoPlot.h - rSide) / 2, w: rSide, h: rSide }
  const squarePlot: Box = { x: autoPlot.x + (autoPlot.w - side) / 2, y: autoPlot.y + (autoPlot.h - side) / 2, w: side, h: side }
  const plotArea = manual
    ? manualPlot(manual, drawBox, manual.target === 'outer' || manual.xMode === 'factor' || manual.yMode === 'factor' ? carve(ca, true).plotArea : null, {
        left: autoPlot.x,
        top: autoPlot.y,
        right: autoPlot.x + autoPlot.w,
        bottom: autoPlot.y + autoPlot.h,
      })
    : round
      ? squarePlot
      : model.pie?.ofPie && pieLabels
        ? // pie of pie: the same 1.15 shrink, on the whole rectangle (356 × 240.6 of 410 × 278.1 measured)
          {
            x: autoPlot.x + (autoPlot.w - autoPlot.w / 1.15) / 2,
            y: autoPlot.y + (autoPlot.h - autoPlot.h / 1.15) / 2,
            w: autoPlot.w / 1.15,
            h: autoPlot.h / 1.15,
          }
        : model.radar
        ? radarPlot
        : autoPlot

  // ── chartSpace frame ───────────────────────────────────
  // (the plot area's own fill / outline — `c:plotArea/c:spPr` — follows the frame)
  if (model.chartSpace.fill || model.chartSpace.stroke) {
    const half = borderW / 2
    background(surface, 'chart-area', () =>
      surface.rect(
        { x: chartArea.x + half, y: chartArea.y + half, w: chartArea.w - borderW, h: chartArea.h - borderW },
        {
          fill: model.chartSpace.fill ?? undefined,
          stroke: model.chartSpace.stroke ?? undefined,
          r: model.chartSpace.radius || undefined,
        },
      ),
    )
  }

  // ── plotArea: `c:plotArea/c:spPr` on the inner plot box (measured); the style's fill is already in the model ─
  surface.layer('plot-frame', () => {
    const own = model.plotAreaFill
    surface.rect(
      plotArea,
      {
        fill: own?.fill ?? undefined,
        stroke: own?.stroke ?? undefined,
      },
      { role: 'plot-frame' },
    )
  })
  if (ctx.dump) {
    ctx.dump.plotArea = { ...plotArea, source: manual ? 'manualLayout' : 'auto' }
    if (titleBox) ctx.dump.title = { ...titleBox }
    if (legendBox && legendLayout) {
      ctx.dump.legend = { ...legendBox, entries: model.legend ? model.legend.entries.length : 0 }
    }
  }

  // ── pie / doughnut (no axes) ───────────────────────────
  if (model.plotKind === 'pie' || model.plotKind === 'doughnut') {
    surface.layer('marks', () =>
      model.pie?.threeD
        ? drawPie3D(model, surface, plotArea, ctx.measure)
        : model.pie?.ofPie
          ? drawOfPie(model, surface, plotArea, ctx.measure)
          : drawPie(model, surface, plotArea, ctx.measure, {
                wrap: labelWrap,
                chart: chartSize,
                // pulled-out slices stay inside the chart (PowerPoint), automatic
                // or manual (`c:plotArea/c:layout`) plot alike
                bounds: labelBounds,
              }),
    )
  }

  // ── radar (polar, no cartesian axes) ───────────────────
  else if (model.radar) {
    paintRadar(model, surface, plotArea, ctx.measure)
  }

  // ── scatter / bubble (two value axes) ──────────────────
  else if (model.axes.xy && model.scatter && sy && sx) {
    // PowerPoint sizes bubbles off the plot area's OUTER box (axis labels included)
    paintScatter(model, surface, plotArea, sy, sx, ctx.measure, manual ? plotArea : carve(ca, false, true).plotArea)
  }

  // ── 3-D columns and bars ────────────────────────────────
  else if (model.threeD && model.axes.value && model.axes.category && model.plots.length > 0) {
    if (model.threeD.kind === 'bar') drawBar3D(model, surface, plotArea, ctx.measure)
    else drawArea3D(model, surface, plotArea, ctx.measure)
  }

  // ── surfaces (mesh over categories × series) ───────────
  else if (model.surface && model.axes.value && model.axes.category) {
    drawSurface(model, surface, plotArea, ctx.measure)
  }

  // ── horizontal bars (value=bottom, category=left) ──────
  else if (horizontalBars && model.axes.value && model.axes.category && vah && cav && model.bar) {
    paintHBars(model, surface, plotArea, model.axes.value, model.axes.category, vah, cav, ctx.measure, ctx.dump)
  }

  // ── cartesian column (bar/line/area, incl. combo) ─────
  else if (model.axes.value && model.axes.category && ca && model.plots.length > 0) {
    const value = model.axes.value
    const value2 = model.axes.value2
    const cat = model.axes.category
    const yRange: [number, number] = value.reversed
      ? [plotArea.y, plotArea.y + plotArea.h]
      : [plotArea.y + plotArea.h, plotArea.y]
    const valScale = valueScale(value, yRange)
    const val2Scale = value2 ? valueScale(value2, yRange) : valScale
    const band = bandScale(cat.categories.length, [plotArea.x, plotArea.x + plotArea.w])
    // `midCat` (area charts): points sit ON the category boundaries, so the
    // first and last reach the plot edges; `between`: mid-band
    const nCat = cat.categories.length
    const anchors =
      cat.crossBetween === 'midCat' && nCat > 1
        ? cat.categories.map((_, i) => plotArea.x + (i / (nCat - 1)) * plotArea.w)
        : cat.categories.map((_, i) => band.center(i))
    const boundaries = [plotArea.x, ...cat.categories.map((_, i) => band.start(i) + band.step)]

    const majorCoords = value.ticks.map(valScale)
    surface.layer('gridlines', () => {
      drawGridlines(surface, {
        plot: plotArea,
        valueVertical: value.vertical,
        major: majorCoords,
        minor: value.minorTicks.map(valScale),
        majorStroke: value.majorGrid,
        minorStroke: value.minorGrid,
      })
    })

    // marks — one pass per plot, in author order (later plots paint on top)
    surface.layer('marks', () => {
      // stock: high-low lines, then the up/down boxes, under the series' markers
      if (model.stock && model.plots[0]) drawStock(surface, model.stock, model.plots[0].series, anchors, band.step, valScale)
      let seriesBase = 0
      for (const rp of model.plots) {
        const plotBase = seriesBase
        seriesBase += rp.series.length
        withSeriesBase(plotBase, () => {
          const axis = rp.secondary && value2 ? value2 : value
          const scale = rp.secondary && value2 ? val2Scale : valScale
          // bars and areas grow from where the category axis crosses (the secondary axis: from 0)
          const cross = rp.secondary && value2 ? Math.max(value2.domain[0], Math.min(value2.domain[1], 0)) : cat.crossValue
          const base = Math.max(plotArea.y, Math.min(plotArea.y + plotArea.h, scale(cross)))
          const rects =
            rp.kind === 'bar' ? drawColBarPlot(surface, plotArea, rp, scale, axis, ctx.measure, model.theme, ctx.dump, base, cross) : null
          // group lines (`c:dropLines`, `c:hiLowLines`, `c:upDownBars`): PowerPoint 16.93
          // draws a line chart's drop / high-low lines under the series and its up / down
          // bars over them; an area's drop lines over the areas
          const groupRows =
            rp.lines && (rp.kind === 'line' || rp.kind === 'area') ? stackLines(rp.series, (rp.line ?? rp.area)!.grouping, model.dispBlanksAs) : null
          const group = (over: boolean) =>
            groupRows && drawGroupLines(surface, rp.lines!, groupRows, anchors, band.step, scale, base, over, rp.kind === 'area')
          group(false)
          if (rp.kind === 'line')
            drawColLinePlot(surface, plotArea, rp, scale, anchors, model.dispBlanksAs, model.theme, axis, ctx.measure, cat.time?.filled)
          else if (rp.kind === 'area') {
            drawColAreaPlot(surface, plotArea, rp, scale, anchors, model.dispBlanksAs, base, cat.time?.filled)
            drawAreaLabels(surface, rp, scale, anchors, model.dispBlanksAs, base, model.theme, axis, ctx.measure)
          }
          group(true)
          // trendlines + error bars: x = category number 1…n
          const step = anchors.length > 1 ? anchors[1] - anchors[0] : 0
          const px = (x: number, v: number) => ({ x: anchors[0] + (x - 1) * step, y: scale(v) })
          rp.series.forEach((s, si) => {
            if (!s.trendline?.length && !s.errBars?.length) return
            const ts = { xs: s.values.map((_, i) => i + 1), ys: s.values, trendline: s.trendline, errBars: s.errBars }
            const at = (i: number) => {
              const v = s.values[i]
              if (v == null) return null
              const r = rects?.find((q) => q.series === si && q.category === i)
              return r ? { x: r.x + r.w / 2, y: scale(v) } : { x: anchors[i], y: scale(v) }
            }
            scoped(surface, { role: 'series-extra', series: si }, () => {
              drawErrorBars(surface, ts, px, (e) => errStroke(e, model.theme), at)
              drawTrendlines(surface, plotArea, drawBox, ts, px, (t) => trendStroke(t, model.theme), trendFont(model.theme), ctx.measure, true)
            })
          })
        })
      }
    })

    const caL = ca
    surface.layer('category-axis', () =>
      drawCategoryAxis(
        surface,
        cat,
        plotArea,
        anchors,
        boundaries,
        // a data table takes over the category labels
        table ? { ...caL, labels: [] } : manual ? wrapRotatedCategoryLabels(cat, caL, plotArea, drawBox.y + drawBox.h, ctx.measure) : caL,
        categoryPlace(cat, value, plotArea, valScale),
      ),
    )
    if (table)
      surface.layer('category-axis', () =>
        background(surface, 'data-table', () => drawDataTable(surface, model, plotArea, boundaries, table, tNames, tHead, tRow, value.format, ctx.measure)),
      )
    if (va)
      surface.layer('value-axis', () =>
        drawValueAxis(surface, value, plotArea, valScale, va, valuePlace(value, cat, plotArea, boundaries, anchors)),
      )
    if (value2 && v2)
      surface.layer('value-axis-2', () => drawValueAxis(surface, value2, plotArea, val2Scale, v2))

    if (ctx.dump) {
      ctx.dump.valueAxis = {
        domain: value.domain,
        step: value.step,
        ticks: value.ticks,
        coords: majorCoords,
      }
      ctx.dump.categoryAxis = { count: cat.categories.length, step: band.step, anchors }
    }
  }

  // ── title ──────────────────────────────────────────────
  if (model.title && titleMeasured) {
    const at = titleAt ?? (titleBox ? { x: titleBox.x, y: titleBox.y + (titleBox.h - titleMeasured.h) / 2 } : null)
    const tbox = model.title.box
    const fs = model.title.runs[0]?.fontSize ?? DEFAULTS.titleFontSize
    if (at)
      surface.layer('title', () => {
        // `c:title/c:spPr`: the text plus 3.6 pt a side, the title band tall
        // (PowerPoint 16.93: "Sales" at 14.4 / 19.2 pt → 43.1 × 21.72 / 55.5 × 27.96)
        if (tbox) {
          const band = titleBand(fs, model.title!.runs[0]?.fontFamily) + (titleMeasured.lines - 1) * titleLine(model.title!.runs[0]?.fontFamily) * fs
          const y = titleBox ? titleBox.y : at.y - (band - titleMeasured.h) / 2
          // an aligned block is as wide as the strip: box the text itself
          const tw = Math.min(titleMeasured.w, ctx.measure(model.title!.runs, { maxWidth: titleMeasured.w, wrap: true }).w)
          const al = model.title!.align
          const x = at.x + (al === 'l' ? 0 : al === 'r' ? titleMeasured.w - tw : (titleMeasured.w - tw) / 2)
          paintPartBox(surface, { x: x - TITLE_INSET, y, w: tw + 2 * TITLE_INSET, h: band }, tbox)
        }
        surface.text(titleMeasured.layout, at, undefined, { role: 'title' })
      })
  }

  // ── legend ─────────────────────────────────────────────
  if (legendLayout && legendBox && model.legend) {
    const lbox = model.legend.box
    surface.layer('legend', () => {
      if (lbox) paintPartBox(surface, legendBox, lbox)
      drawLegend(surface, legendLayout, legendBox)
    })
  }
}

// ── scatter / bubble ───────────────────────────────────────

/**
 * The largest bubble's diameter at `c:bubbleScale` 100, pt: 3/13 of the
 * shorter side of the plot area's OUTER box plus 12 pt. Measured through
 * PowerPoint's object model (`Point.Width`, `PlotArea.Width / Height`) on
 * wide, tall, square and narrow charts (diameters 39.2–78.5 pt, exact to
 * 0.01 pt) and on the `scatter/bubble` reference (title + legend: 104.3 pt).
 */
export function bubbleMaxDiameter(outer: Box): number {
  return (3 / 13) * (Math.min(outer.w, outer.h) + 12)
}
/** @deprecated The old fit (0.245 × the inner plot's shorter side); see {@link bubbleMaxDiameter}. */
export const BUBBLE_MAX_D = 0.245

function paintScatter(
  model: ChartModel,
  surface: Surface,
  plot: Box,
  syLayout: ValueAxisLayout,
  sxLayout: ReturnType<typeof layoutValueAxisH>,
  measure: MeasureText,
  /** The plot area's outer box (inner plot + axis label gutters). */
  outer: Box = plot,
): void {
  const { x: xAxis, y: yAxis } = model.axes.xy!
  const sc = model.scatter!
  const xScale = linearScale(
    xAxis.domain,
    xAxis.reversed ? [plot.x + plot.w, plot.x] : [plot.x, plot.x + plot.w],
  )
  const yScale = linearScale(
    yAxis.domain,
    yAxis.reversed ? [plot.y, plot.y + plot.h] : [plot.y + plot.h, plot.y],
  )

  surface.layer('gridlines', () => {
    drawGridlines(surface, {
      plot,
      valueVertical: true,
      major: yAxis.ticks.map(yScale),
      minor: yAxis.minorTicks.map(yScale),
      majorStroke: yAxis.majorGrid,
      minorStroke: yAxis.minorGrid,
    })
    drawGridlines(surface, {
      plot,
      valueVertical: false,
      major: xAxis.ticks.map(xScale),
      minor: xAxis.minorTicks.map(xScale),
      majorStroke: xAxis.majorGrid,
      minorStroke: xAxis.minorGrid,
    })
  })

  let sizeToR: ((v: number) => number) | null = null
  if (sc.bubble) {
    const sizes = model.series.flatMap((s) => s.size ?? []).filter((v) => Number.isFinite(v) && v > 0)
    const maxS = sizes.length ? Math.max(...sizes) : 1
    const maxR = (bubbleMaxDiameter(outer) * sc.bubbleScale) / 100 / 2
    sizeToR =
      sc.sizeRepresents === 'w'
        ? (v: number) => (Math.max(v, 0) / maxS) * maxR
        : (v: number) => Math.sqrt(Math.max(v, 0) / maxS) * maxR
  }

  const connect = ['line', 'lineMarker', 'smooth', 'smoothMarker'].includes(sc.style)
  const smooth = sc.style === 'smooth' || sc.style === 'smoothMarker'

  const draw: ScatterSeriesDraw[] = model.series.map((s, si) => {
    const n = Math.min(s.x?.length ?? 0, s.y?.length ?? 0)
    const points: Pt[] = []
    const sizes: number[] = []
    for (let i = 0; i < n; i++) {
      points.push({ x: xScale(s.x![i]), y: yScale(s.y![i]) })
      if (sizeToR && s.size) sizes.push(sizeToR(s.size[i] ?? 0))
    }
    return {
      points,
      sizes: sizeToR && s.size ? sizes : undefined,
      color: s.color,
      marker: resolveMarker(s, si, model.theme),
      connect,
      smooth,
      series: si,
      bubble: sizeToR && s.size
        ? { fill: s.noFill ? null : s.fill, line: s.line, pointFills: s.pointFills, pointLines: s.pointLines }
        : undefined,
    }
  })

  surface.layer('marks', () => {
    drawScatter(surface, plot, draw)
    const px = (x: number, v: number) => ({ x: xScale(x), y: yScale(v) })
    model.series.forEach((s, si) => {
      if (!s.trendline?.length && !s.errBars?.length) return
      const ts = { xs: s.x ?? [], ys: s.y ?? [], trendline: s.trendline, errBars: s.errBars }
      scoped(surface, { role: 'series-extra', series: si }, () => {
        drawErrorBars(surface, ts, px, (e) => errStroke(e, model.theme), (i) => draw[si].points[i] ?? null)
        drawTrendlines(surface, plot, labelBounds ?? plot, ts, px, (t) => trendStroke(t, model.theme), trendFont(model.theme), measure)
      })
    })
  })
  // labels: beside each point (default right), a series' own over the plot's
  surface.layer('data-labels', () =>
    model.series.forEach((s, si) => {
      const dl = s.dLbls ?? sc.dLbls
      if (!anyLabels(dl)) return
      const d = draw[si]
      drawPointLabels(surface, {
        points: d.points.map((p, i) => ({ series: si, category: i, value: s.y![i], x: p.x, y: p.y })),
        format: yAxis.format,
        position: 'r',
        font: labelFont(dl!, model.theme),
        measure,
        offset: d.marker.symbol !== 'none' ? d.marker.size / 2 : 0,
        label: (p) =>
          pointLabel(dl, p.category, { range: s.labelRange?.[p.category] ?? undefined, series: s.name, category: xAxis.format(s.x![p.category]), value: p.value, bubble: s.size ? String(s.size[p.category]) : undefined }, yAxis.format, model.theme, s.color, pointPos('r'), labelWrap),
      })
    }),
  )
  surface.layer('category-axis', () => drawValueAxisH(surface, xAxis, plot, xScale, sxLayout))
  surface.layer('value-axis', () => drawValueAxis(surface, yAxis, plot, yScale, syLayout))
}

// ── column plot painters (single-plot + combo) ────────────

/**
 * `c:plotArea/c:layout`: the plot box from its manual layout. `auto` is the
 * automatic plot (with the axis gutters) — the default spot of `factor` x / y,
 * and with `outer` target the gutters come off the box again.
 */
function manualPlot(
  m: NonNullable<ChartModel['plotAreaLayout']>,
  drawBox: Box,
  auto: Box | null,
  bare: { left: number; top: number; right: number; bottom: number },
): Box {
  const W = drawBox.w
  const H = drawBox.h
  // the automatic box the layout replaces: the plot (inner) or plot + gutters (outer)
  const g = auto
    ? { l: auto.x - bare.left, t: auto.y - bare.top, r: bare.right - (auto.x + auto.w), b: bare.bottom - (auto.y + auto.h) }
    : { l: 0, t: 0, r: 0, b: 0 }
  const outer = m.target === 'outer'
  const def = auto ? (outer ? { x: auto.x - g.l, y: auto.y - g.t } : { x: auto.x, y: auto.y }) : { x: drawBox.x, y: drawBox.y }
  const x = (m.xMode === 'factor' ? def.x : drawBox.x) + m.x * W
  const y = (m.yMode === 'factor' ? def.y : drawBox.y) + m.y * H
  const box = { x, y, w: m.w * W, h: m.h * H }
  return outer ? { x: box.x + g.l, y: box.y + g.t, w: Math.max(0, box.w - g.l - g.r), h: Math.max(0, box.h - g.t - g.b) } : box
}

/** A value axis' scale over `range` — logarithmic for `scaling/logBase`. */
function valueScale(axis: ResolvedValueAxis, range: [number, number]): (v: number) => number {
  return axis.logBase ? logScale(axis.domain, range, axis.logBase) : linearScale(axis.domain, range)
}

/** Where `v` falls along a value axis, 0 = its min end … 1 = its max end (log-aware). */
function valueFrac(axis: ResolvedValueAxis, v: number): number {
  const [a, b] = axis.domain
  if (axis.logBase) {
    const l = Math.log
    return (l(Math.max(v, a)) - l(a)) / (l(b) - l(a) || 1)
  }
  return (v - a) / (b - a || 1)
}

/** Where a column chart's value axis crosses the categories, 0 = left … 1 = right of the plot. */
function valueCrossFrac(value: ResolvedValueAxis, cat: ResolvedCategoryAxis): number {
  const n = cat.categories.length
  // (`c:axPos` is ignored, as Office does)
  const c = value.crossCat
  const f =
    c === 'min'
      ? 0
      : c === 'max'
        ? 1
        : cat.crossBetween === 'between'
          ? Math.max(0, Math.min(1, (c - 1) / (n || 1)))
          : Math.max(0, Math.min(1, (c - 1) / Math.max(1, n - 1)))
  return cat.reversed ? 1 - f : f
}

/** Column charts: the plot side the category labels need room on (null = inside the plot). */
function categoryLabelSide(cat: ResolvedCategoryAxis, value: ResolvedValueAxis): 'b' | 't' | null {
  if (cat.labelPos === 'none') return null
  const top = (f: number) => (value.reversed ? f <= 1e-9 : f >= 1 - 1e-9)
  const bottom = (f: number) => (value.reversed ? f >= 1 - 1e-9 : f <= 1e-9)
  if (cat.labelPos === 'high') return value.reversed ? 'b' : 't'
  if (cat.labelPos === 'low') return value.reversed ? 't' : 'b'
  const f = valueFrac(value, cat.crossValue)
  return bottom(f) ? 'b' : top(f) ? 't' : null
}

/** Column charts: the plot side the value labels need room on (null = inside the plot). */
function valueLabelSide(value: ResolvedValueAxis, cat: ResolvedCategoryAxis): 'l' | 'r' | null {
  if (value.labelPos === 'none') return valueCrossFrac(value, cat) >= 1 - 1e-9 ? 'r' : 'l'
  if (value.labelPos === 'high') return cat.reversed ? 'l' : 'r'
  if (value.labelPos === 'low') return cat.reversed ? 'r' : 'l'
  const f = valueCrossFrac(value, cat)
  return f <= 1e-9 ? 'l' : f >= 1 - 1e-9 ? 'r' : null
}

/**
 * The category axis of a column chart: its line at the crossing value, `out`
 * ticks away from the plot (down unless the line is the top edge), labels
 * next to the line or at the plot's high / low edge.
 */
function categoryPlace(cat: ResolvedCategoryAxis, value: ResolvedValueAxis, plot: Box, scale: (v: number) => number): AxisPlace {
  const line = Math.max(plot.y, Math.min(plot.y + plot.h, scale(cat.crossValue)))
  const out: 1 | -1 = line <= plot.y + 0.01 ? -1 : 1
  const side = categoryLabelSide(cat, value)
  const labelEdge = side === 'b' ? plot.y + plot.h : side === 't' ? plot.y : line
  const labelDir: 1 | -1 = side === 't' ? -1 : side === 'b' ? 1 : out
  return { line, out, labelEdge, labelDir, gutterDir: side === 't' ? -1 : 1 }
}

/** The value axis of a column chart: at its crossing, `out` ticks + labels to the left unless at the right edge. */
function valuePlace(value: ResolvedValueAxis, cat: ResolvedCategoryAxis, plot: Box, boundaries: number[], anchors: number[]): AxisPlace {
  void boundaries
  void anchors
  const line = plot.x + valueCrossFrac(value, cat) * plot.w
  const out: 1 | -1 = line >= plot.x + plot.w - 0.01 ? 1 : -1
  const side = valueLabelSide(value, cat)
  const labelEdge = side === 'l' ? plot.x : side === 'r' ? plot.x + plot.w : line
  const labelDir: 1 | -1 = side === 'l' ? -1 : side === 'r' ? 1 : out
  return { line, out, labelEdge, labelDir, gutterDir: side === 'r' ? 1 : -1 }
}

function drawColBarPlot(
  surface: Surface,
  plot: Box,
  rp: ResolvedPlot,
  scale: (v: number) => number,
  axis: ResolvedValueAxis,
  measure: MeasureText,
  theme: ChartTheme,
  dump: LayoutDump | undefined,
  baseline: number,
  cross: number,
): BarRect[] {
  const b = rp.bar!
  const grouping = b.grouping === 'standard' ? 'clustered' : b.grouping
  const rects = drawBars(surface, {
    plot,
    values: rp.series.map((s) => s.values),
    fills: rp.series.map((s) => (s.noFill ? null : s.fill)),
    pointFills: rp.series.map((s) => s.pointFills),
    outlines: rp.series.map((s) => s.line),
    grouping,
    barDir: 'col',
    gapWidth: b.gapWidth,
    overlap: b.overlap,
    valueAt: scale,
    baseline,
    annotate: true,
    // `c:invertIfNegative`: a bar on the far side of the category axis (a clustered
    // bar below the crossing value — all of them when it crosses at the maximum)
    inverted: (r) => !!rp.series[r.series]?.invertIfNegative && (grouping === 'clustered' ? r.value < cross : r.value < 0),
  })
  if (b.serLines) drawSerLines(surface, rects, 'col', b.serLines)
  if (dump) {
    dump.bars = (dump.bars ?? []).concat(
      rects.map((r) => ({
        series: r.series,
        category: r.category,
        value: r.value,
        rect: [Math.round(r.x), Math.round(r.y), Math.round(r.w), Math.round(r.h)],
      })),
    )
  }
  {
    const labels = drawSeriesBarLabels(surface, {
      plot,
      rects,
      series: rp.series,
      plotDl: b.dLbls,
      axisFormat: axis.format,
      grouping,
      barDir: 'col',
      theme,
      measure,
    })
    if (dump && labels.length) {
      dump.labels = (dump.labels ?? []).concat(
        labels.map((l) => ({
          series: l.series,
          category: l.category,
          text: l.text,
          rect: [Math.round(l.x), Math.round(l.y), Math.round(l.w), Math.round(l.h)],
        })),
      )
    }
  }
  return rects
}

function drawColLinePlot(
  surface: Surface,
  plot: Box,
  rp: ResolvedPlot,
  scale: (v: number) => number,
  anchors: number[],
  dispBlanksAs: 'gap' | 'zero' | 'span',
  theme: ChartTheme,
  axis: ResolvedValueAxis,
  measure: MeasureText,
  /** Date axis: slots that hold data — the line runs straight across the empty ones. */
  filled?: boolean[],
): void {
  const l = rp.line!
  const stacked = stackLines(rp.series, l.grouping, dispBlanksAs)
  const markers = rp.series.map((s, si) => (l.marker || s.marker ? resolveMarker(s, si, theme) : null))
  rp.series.forEach((s, si) => {
    const pts = stacked[si]
      .map((v, i) => (v == null ? null : ({ x: anchors[i], y: scale(v) } as Pt)))
      .filter((_, i) => !filled || filled[i])
    const cats = stacked[si].map((_, i) => i).filter((i) => !filled || filled[i])
    drawLine(surface, {
      series: si,
      categories: cats,
      plot,
      points: pts,
      color: s.color,
      // `ln: none` (a stock series) — markers only
      width: s.line === null ? 0 : (s.line?.width ?? SERIES_LINE_WIDTH),
      dash: s.line?.dash,
      extras: s.line ? { join: s.line.join, miterLimit: s.line.miterLimit, compound: s.line.compound, head: s.line.head, tail: s.line.tail } : undefined,
      smooth: s.smooth ?? l.smooth,
      connectGaps: dispBlanksAs === 'span',
      marker: markers[si],
    })
  })
  // labels over every line of the plot; a series' own `dLbls` overrides the plot's
  rp.series.forEach((s, si) => {
    const dl = s.dLbls ?? l.dLbls
    if (!anyLabels(dl)) return
    const m = markers[si]
    drawPointLabels(surface, {
      points: stacked[si].flatMap((v, i) =>
        v == null || s.values[i] == null || (!overMax && (scale(v) < plot.y - 0.5 || scale(v) > plot.y + plot.h + 0.5))
          ? []
          : [{ series: si, category: i, value: s.values[i]!, x: anchors[i], y: scale(v) }],
      ),
      format: axis.format,
      position: 'r',
      font: labelFont(dl!, theme),
      measure,
      offset: m && m.symbol !== 'none' ? m.size / 2 : 0,
      label: (p) =>
        pointLabel(dl, p.category, { range: s.labelRange?.[p.category] ?? undefined, series: s.name, category: String(s.categories[p.category] ?? ''), value: p.value }, axis.format, theme, s.color, pointPos('r'), labelWrap),
    })
  })
}

/**
 * `c:stockChart` extras over its categories: series [open,] high, low, close.
 * Up/down boxes are `step / (1 + gapWidth/100)` wide, like a column.
 */
function drawStock(
  surface: Surface,
  st: NonNullable<ChartModel['stock']>,
  series: ResolvedSeries[],
  anchors: number[],
  step: number,
  scale: (v: number) => number,
): void {
  const ohlc = series.length >= 4
  const [open, high, low, close] = ohlc ? series : [null, ...series]
  if (!high || !low) return
  anchors.forEach((x, i) => {
    const hi = high.values[i]
    const lo = low.values[i]
    scoped(surface, { role: 'group-line', category: i }, () => {
      if (st.hiLowLines && hi != null && lo != null) surface.line({ x, y: scale(hi) }, { x, y: scale(lo) }, st.hiLowLines)
      const o = open?.values[i]
      const c = close?.values[i]
      if (st.upDownBars && o != null && c != null && o !== c) {
        const w = step / (1 + st.upDownBars.gapWidth / 100)
        const look = c > o ? st.upDownBars.up : st.upDownBars.down
        const y0 = scale(Math.max(o, c))
        surface.rect({ x: x - w / 2, y: y0, w, h: scale(Math.min(o, c)) - y0 }, { fill: look.fill ?? undefined, stroke: look.stroke ?? undefined })
      }
    })
  })
}

/**
 * A line / area plot's group lines over its plotted (stacked) values:
 * drop lines from every point to the category axis (`base`), a high-low line
 * per category from the highest point of all series to the lowest, and an
 * up / down box from the first series' point to the last series'. `over`:
 * the pass after the series (up / down bars; an area's drop lines).
 */
function drawGroupLines(
  surface: Surface,
  gl: NonNullable<ResolvedPlot['lines']>,
  rows: (number | null)[][],
  anchors: number[],
  step: number,
  scale: (v: number) => number,
  base: number,
  over: boolean,
  area: boolean,
): void {
  if (gl.drop && over === area)
    rows.forEach((row, si) =>
      anchors.forEach((x, i) => {
        const v = row[i]
        if (v != null) point(surface, si, i, () => surface.line({ x, y: scale(v) }, { x, y: base }, gl.drop!))
      }),
    )
  anchors.forEach((x, i) => {
    const vs = rows.map((r) => r[i]).filter((v): v is number => v != null)
    const o = rows[0]?.[i]
    const c = rows.length > 1 ? rows[rows.length - 1][i] : null
    scoped(surface, { role: 'group-line', category: i }, () => {
      if (gl.hiLow && !over && vs.length > 1) surface.line({ x, y: scale(Math.max(...vs)) }, { x, y: scale(Math.min(...vs)) }, gl.hiLow)
      if (gl.upDown && over && o != null && c != null && o !== c) {
        const w = step / (1 + gl.upDown.gapWidth / 100)
        const look = c > o ? gl.upDown.up : gl.upDown.down
        const y0 = scale(Math.max(o, c))
        surface.rect({ x: x - w / 2, y: y0, w, h: scale(Math.min(o, c)) - y0 }, { fill: look.fill ?? undefined, stroke: look.stroke ?? undefined })
      }
    })
  })
}

/**
 * `c:dTable`: a header row (categories) under the plot, one row per series
 * with its key and name in a header column left of the plot. The top-left
 * cell stays empty and unframed. Borders: #868686 0.75 pt (measured).
 */
function drawDataTable(
  surface: Surface,
  model: ChartModel,
  plot: Box,
  bounds: number[],
  t: NonNullable<ChartModel['dTable']>,
  names: MeasuredText[],
  head: number,
  row: number,
  format: (v: number) => string,
  measure: MeasureText,
): void {
  const series = model.plots.flatMap((rp) => rp.series)
  const fs = t.font.fontSize ?? DEFAULTS.legendFontSize
  const x0 = plot.x - head
  const x1 = plot.x + plot.w
  const y0 = plot.y + plot.h
  const y1 = y0 + (1 + series.length) * row
  const line: Stroke = { paint: { kind: 'solid', color: '#868686' }, width: 0.75 }
  const cats = model.axes.category?.categories ?? []
  const fmtCat = model.axes.category?.format ?? String
  const centred = (text: string, x: number, w: number, y: number) => {
    const m = measure([{ text, ...t.font }])
    surface.text(m.layout, { x: x + (w - m.w) / 2, y: y + (row - m.h) / 2 })
  }
  cats.forEach((c, i) => centred(fmtCat(c), bounds[i], bounds[i + 1] - bounds[i], y0))
  series.forEach((s, k) => {
    const y = y0 + (k + 1) * row
    let x = x0 + 3
    if (t.keys) {
      const ks = KEY * fs
      surface.rect({ x: x0 + KEY_INSET * fs, y: y + (row - ks) / 2, w: ks, h: ks }, { fill: s.fill })
      x = x0 + (KEY + 2 * KEY_INSET) * fs
    }
    surface.text(names[k].layout, { x, y: y + (row - names[k].h) / 2 })
    cats.forEach((_, i) => {
      const v = s.values[i]
      if (v != null && Number.isFinite(v)) centred(format(v), bounds[i], bounds[i + 1] - bounds[i], y)
    })
  })
  if (t.horz)
    for (let k = 1; k <= series.length; k++) surface.line({ x: k === 1 ? x0 : x0, y: y0 + k * row }, { x: x1, y: y0 + k * row }, line)
  if (t.vert) {
    surface.line({ x: plot.x, y: y0 }, { x: plot.x, y: y1 }, line)
    for (const b of bounds.slice(1, -1)) surface.line({ x: b, y: y0 }, { x: b, y: y1 }, line)
  }
  if (t.outline)
    surface.path(
      [['M', plot.x, y0], ['L', x1, y0], ['L', x1, y1], ['L', x0, y1], ['L', x0, y0 + row], ['L', plot.x, y0 + row], ['Z']],
      { stroke: line },
    )
}

const POINT_POS = new Set<PointLabelPos>(['ctr', 't', 'b', 'l', 'r'])
const BAR_POS = new Set<LabelPos>(['ctr', 'inEnd', 'inBase', 'outEnd'])

/**
 * Data labels wrap past a fifth of the chart's width (PowerPoint 16.93: a
 * 432 pt chart wraps "2024; South; 31" after "South;"). Set per paint.
 */
let labelWrap: number | undefined
/** The chart's size, pt (`manualLayout` / `c15:layout` fractions are of it). */
let chartSize = { w: 0, h: 0 }
/** `c:showDLblsOverMax` — false: no label on a point past the value axis (a bar running out of the plot). */
let overMax = true
const pastPlot = (plot: Box, r: { x: number; y: number; w: number; h: number }) =>
  r.y < plot.y - 0.5 || r.y + r.h > plot.y + plot.h + 0.5 || r.x < plot.x - 0.5 || r.x + r.w > plot.x + plot.w + 0.5

/** The chart's drawing box — data labels past the plot stay inside it. Set per paint. */
let labelBounds: Box | undefined

/** The trendline label's font: the chart's text at the data-label size. */
function trendFont(theme: ChartTheme) {
  return { fontFamily: theme.fontFamily, fontSize: theme.fontSize ?? DEFAULTS.labelFontSize, color: theme.fontColor }
}

/** `c:dLblPos` for points (line, scatter): an allowed value or `dflt`. */
function pointPos(dflt: PointLabelPos) {
  return (p: string | undefined): PointLabelPos => (POINT_POS.has(p as PointLabelPos) ? (p as PointLabelPos) : dflt)
}

/**
 * `c:dLblPos` for bars: clustered default `outEnd`, stacked `ctr`; `bestFit`
 * and (stacked) `outEnd` are not allowed there and fall back to the default
 * (MS-OI29500, dLblPos).
 */
function barPos(grouping: string) {
  const stacked = grouping !== 'clustered'
  return (p: string | undefined): LabelPos => {
    const dflt: LabelPos = stacked ? 'ctr' : 'outEnd'
    if (!BAR_POS.has(p as LabelPos) || (stacked && p === 'outEnd')) return dflt
    return p as LabelPos
  }
}

/** One point's label — its `c:dLbl` over the series' / plot's labels — ready to draw; null = none. */
function pointLabel<P extends string>(
  base: DataLabels | null | undefined,
  idx: number,
  facts: Omit<LabelFacts, 'value'> & { value: number },
  axisFormat: (v: number) => string,
  theme: ChartTheme,
  keyColor: string,
  pos: (p: string | undefined) => P,
  maxWidth?: number,
): LabelSpec<P> | null {
  const dl = pointDl(base, idx)
  if (!dl) return null
  const fmt = dl.numFmt ? makeFormatter(dl.numFmt) : axisFormat
  const runs = labelText(dl, { ...facts, value: fmt(facts.value) }, labelFont(dl, theme))
  return { runs, position: pos(dl.position), maxWidth, ...labelExtras(dl, theme, keyColor, false, chartSize) }
}



function drawColAreaPlot(
  surface: Surface,
  plot: Box,
  rp: ResolvedPlot,
  scale: (v: number) => number,
  anchors: number[],
  dispBlanksAs: 'gap' | 'zero' | 'span',
  baseY: number,
  filled?: boolean[],
): void {
  const a = rp.area!
  const stacked = stackLines(rp.series, a.grouping, dispBlanksAs)
  const stackedMode = a.grouping !== 'standard'
  let prev: Pt[] | number = baseY
  rp.series.forEach((s, si) => {
    const upper = stacked[si]
      .map((v, i) => (v == null || (filled && !filled[i]) ? null : ({ x: anchors[i], y: scale(v) } as Pt)))
      .filter((p): p is Pt => p != null)
    const xs = stacked[si].flatMap((v, i): [number, number][] => (v == null || (filled && !filled[i]) ? [] : [[i, anchors[i]]]))
    drawArea(surface, {
      series: si,
      xs,
      plot,
      upper,
      lower: stackedMode ? prev : baseY,
      color: s.color,
      // a gradient or an explicit alpha is used as is; a plain color keeps the default translucency
      fill: s.ownFill && (s.fill.kind !== 'solid' || s.fill.alpha != null) ? s.fill : undefined,
      smooth: false,
      alpha: stackedMode ? 1 : 0.75,
      // PowerPoint: no `a:ln` → no outline; with one, the whole polygon is outlined
      lineWidth: 0,
      line: s.line,
    })
    if (stackedMode) prev = upper
  })
}

/**
 * Area labels: centred in each series' band at its category — halfway
 * between the area's top and the one below (the baseline for a standard
 * area). PowerPoint lets no `dLblPos` be set on an area (always `ctr`).
 */
function drawAreaLabels(
  surface: Surface,
  rp: ResolvedPlot,
  scale: (v: number) => number,
  anchors: number[],
  dispBlanksAs: 'gap' | 'zero' | 'span',
  baseY: number,
  theme: ChartTheme,
  axis: { format: (v: number) => string },
  measure: MeasureText,
): void {
  const a = rp.area!
  const stacked = stackLines(rp.series, a.grouping, dispBlanksAs)
  const stackedMode = a.grouping !== 'standard'
  rp.series.forEach((s, si) => {
    const dl = s.dLbls ?? a.dLbls
    if (!anyLabels(dl)) return
    const points = stacked[si].flatMap((v, i) => {
      if (v == null || s.values[i] == null) return []
      const below = stackedMode && si > 0 ? stacked[si - 1][i] : null
      const y0 = below != null ? scale(below) : baseY
      return [{ series: si, category: i, value: s.values[i]!, x: anchors[i], y: (scale(v) + y0) / 2 }]
    })
    drawPointLabels(surface, {
      points,
      format: axis.format,
      position: 'ctr',
      font: labelFont(dl!, theme),
      measure,
      offset: 0,
      label: (p) =>
        pointLabel(dl, p.category, { range: s.labelRange?.[p.category] ?? undefined, series: s.name, category: String(s.categories[p.category] ?? ''), value: p.value }, axis.format, theme, s.color, () => 'ctr' as const, labelWrap),
    })
  })
}

/**
 * `c:serLines`: per series, the end of its segment (away from the baseline)
 * joined to the same series' end in the next category, across the gap.
 */
function drawSerLines(surface: Surface, rects: readonly BarRect[], dir: 'col' | 'bar', stroke: Stroke): void {
  const at = new Map(rects.map((r) => [`${r.series}:${r.category}`, r]))
  // the segment's far end: the top / right edge of a positive one, bottom / left of a negative
  const end = (r: BarRect) => (dir === 'col' ? (r.value >= 0 ? r.y : r.y + r.h) : r.value >= 0 ? r.x + r.w : r.x)
  for (const a of rects) {
    const b = at.get(`${a.series}:${a.category + 1}`)
    if (!b) continue
    scoped(surface, { role: 'series-extra', series: a.series }, () => {
      if (dir === 'col') {
        const fwd = b.x > a.x
        surface.line({ x: fwd ? a.x + a.w : a.x, y: end(a) }, { x: fwd ? b.x : b.x + b.w, y: end(b) }, stroke)
      } else {
        const fwd = b.y > a.y
        surface.line({ x: end(a), y: fwd ? a.y + a.h : a.y }, { x: end(b), y: fwd ? b.y : b.y + b.h }, stroke)
      }
    })
  }
}

// ── horizontal bars ───────────────────────────────────────

function paintHBars(
  model: ChartModel,
  surface: Surface,
  plot: Box,
  value: ResolvedValueAxis,
  cat: ResolvedCategoryAxis,
  vah: ReturnType<typeof layoutValueAxisH>,
  cav: CategoryAxisLayout,
  measure: MeasureText,
  dump?: LayoutDump,
): void {
  const bar = model.bar!
  // value runs along x; category runs down y (reversed → first category at bottom)
  const valScale = valueScale(value, value.reversed ? [plot.x + plot.w, plot.x] : [plot.x, plot.x + plot.w])
  const band = bandScale(
    cat.categories.length,
    cat.reversed ? [plot.y + plot.h, plot.y] : [plot.y, plot.y + plot.h],
  )
  const anchors = cat.categories.map((_, i) => band.center(i))
  const boundaries = [
    cat.reversed ? plot.y + plot.h : plot.y,
    ...cat.categories.map((_, i) => band.start(i) + band.step),
  ]

  surface.layer('gridlines', () =>
    drawGridlines(surface, {
      plot,
      valueVertical: false,
      major: value.ticks.map(valScale),
      minor: value.minorTicks.map(valScale),
      majorStroke: value.majorGrid,
      minorStroke: value.minorGrid,
    }),
  )

  const baseline = Math.max(plot.x, Math.min(plot.x + plot.w, valScale(cat.crossValue)))
  const grouping = bar.grouping === 'standard' ? 'clustered' : bar.grouping
  let rects: ReturnType<typeof drawBars> = []
  surface.layer('marks', () => {
    rects = drawBars(surface, {
      plot,
      values: model.series.map((s) => s.values),
      fills: model.series.map((s) => (s.noFill ? null : s.fill)),
      pointFills: model.series.map((s) => s.pointFills),
      outlines: model.series.map((s) => s.line),
      grouping,
      barDir: 'bar',
      gapWidth: bar.gapWidth,
      overlap: bar.overlap,
      valueAt: valScale,
      baseline,
      catReversed: cat.reversed,
      inverted: (r) =>
        !!model.series[r.series]?.invertIfNegative && (grouping === 'clustered' ? r.value < cat.crossValue : r.value < 0),
    })
    if (bar.serLines) drawSerLines(surface, rects, 'bar', bar.serLines)
  })
  if (dump) {
    dump.bars = (dump.bars ?? []).concat(
      rects.map((r) => ({
        series: r.series,
        category: r.category,
        value: r.value,
        rect: [Math.round(r.x), Math.round(r.y), Math.round(r.w), Math.round(r.h)],
      })),
    )
  }

  if (bar.dLbls || model.series.some((s) => s.dLbls)) {
    let labels: ReturnType<typeof drawBarLabels> = []
    surface.layer('data-labels', () => {
      labels = drawSeriesBarLabels(surface, {
        plot,
        rects,
        series: model.series,
        plotDl: bar.dLbls,
        axisFormat: value.format,
        grouping,
        barDir: 'bar',
        theme: model.theme,
        measure,
      })
    })
    if (dump) {
      dump.labels = (dump.labels ?? []).concat(
        labels.map((l) => ({
          series: l.series,
          category: l.category,
          text: l.text,
          rect: [Math.round(l.x), Math.round(l.y), Math.round(l.w), Math.round(l.h)],
        })),
      )
    }
  }

  // trendlines + error bars: the value runs along x, category number 1…n down y
  surface.layer('marks', () => {
    const step = anchors.length > 1 ? anchors[1] - anchors[0] : 0
    const px = (x: number, v: number) => ({ x: valScale(v), y: anchors[0] + (x - 1) * step })
    model.series.forEach((s, si) => {
      if (!s.trendline?.length && !s.errBars?.length) return
      const ts = { xs: s.values.map((_, i) => i + 1), ys: s.values, trendline: s.trendline, errBars: s.errBars }
      const at = (i: number) => {
        const v = s.values[i]
        const r = rects.find((q) => q.series === si && q.category === i)
        return v == null ? null : r ? { x: valScale(v), y: r.y + r.h / 2 } : { x: valScale(v), y: anchors[i] }
      }
      scoped(surface, { role: 'series-extra', series: si }, () => {
        drawErrorBars(surface, ts, px, (e) => errStroke(e, model.theme), at)
        drawTrendlines(surface, plot, labelBounds ?? plot, ts, px, (t) => trendStroke(t, model.theme), trendFont(model.theme), measure, true)
      })
    })
  })
  surface.layer('value-axis', () => drawValueAxisH(surface, value, plot, valScale, vah))
  surface.layer('category-axis', () => drawCategoryAxisV(surface, cat, plot, anchors, boundaries, cav, baseline))
}

// ── radar ──────────────────────────────────────────────────

function paintRadar(model: ChartModel, surface: Surface, plot: Box, measure: MeasureText): void {
  const r = model.radar!
  const font = {
    fontFamily: model.theme.fontFamily,
    fontSize: (model.theme.fontSize ?? DEFAULTS.axisFontSize),
    color: model.theme.fontColor,
  }
  const catLabels = model.categories.map((c) => measure([{ text: String(c), ...font }]))
  const ax = r.axis
  const tickLabels =
    ax.labelPos === 'none'
      ? []
      : r.ticks.map((t) => measure([{ text: r.format(t), ...ax.tickLabel, ...(ax.labelColor?.(t) ? { color: ax.labelColor(t) } : {}) }]))
  const size = Math.min(plot.w, plot.h)
  const radius = size / 2 // the plot square is already inset for the labels
  const geo = radarGeometry({
    cx: plot.x + plot.w / 2,
    cy: plot.y + plot.h / 2,
    radius,
    domain: r.domain,
    count: model.categories.length,
  })
  const filled = r.style === 'filled'

  surface.layer('radar-grid', () => drawRadarGrid(surface, geo, { ticks: r.ticks, grid: r.grid, categoryLabels: catLabels }))
  surface.layer('marks', () =>
    drawRadar(
      surface,
      geo,
      model.series.map((s, si) => ({
        values: s.values,
        color: s.color,
        // a filled radar is an area (its own fill, outlined only by its own
        // line); an unfilled one is a line that ignores the fill
        fill: filled ? (s.noFill ? null : s.fill) : null,
        line: s.line,
        marker: s.marker ? resolveMarker(s, si, model.theme) : undefined,
        series: si,
      })),
      r.style,
    ),
  )
  // the axis over the series, as PowerPoint draws it
  surface.layer('value-axis', () => drawRadarAxis(surface, geo, { ticks: r.ticks, line: ax.axisLine, tickLabels }))
  // labels outward along each spoke (PowerPoint: no `dLblPos` on a radar)
  surface.layer('data-labels', () =>
    model.series.forEach((s, si) => {
      const dl = s.dLbls ?? r.dLbls
      if (!anyLabels(dl)) return
      drawPointLabels(surface, {
        points: s.values.flatMap((v, i) => (v == null || !Number.isFinite(v) ? [] : [{ series: si, category: i, value: v, ...geo.point(i, v) }])),
        format: r.format,
        position: 'r',
        font: labelFont(dl!, model.theme),
        measure,
        offset: r.style === 'marker' ? 2.75 : 0,
        radialFrom: { x: geo.cx, y: geo.cy },
        label: (p) =>
          pointLabel(dl, p.category, { range: s.labelRange?.[p.category] ?? undefined, series: s.name, category: String(model.categories[p.category] ?? ''), value: p.value }, r.format, model.theme, s.color, () => 'r' as const, labelWrap),
      })
    }),
  )
}

// ── bar data labels ────────────────────────────────────────

/**
 * Value labels for bar/column rects, series by series: a series' own `dLbls`
 * overrides the plot's (`c:ser/c:dLbls` vs `c:barChart/c:dLbls`). `numFmt`
 * on the labels wins over the value axis' format. Hidden points get none.
 */
function drawSeriesBarLabels(
  surface: Surface,
  inp: {
    plot: Box
    rects: BarRect[]
    series: ResolvedSeries[]
    plotDl: DataLabels | null
    axisFormat: (v: number) => string
    grouping: string
    barDir: 'col' | 'bar'
    theme: ChartTheme
    measure: MeasureText
  },
): BarLabelBox[] {
  const out: BarLabelBox[] = []
  const pos = barPos(inp.grouping)
  inp.series.forEach((s, si) => {
    const dl = s.dLbls ?? inp.plotDl
    if (!anyLabels(dl)) return
    out.push(
      ...drawBarLabels(surface, {
        plot: inp.plot,
        rects: inp.rects.filter((r) => r.series === si && s.pointFills?.[r.category] !== null && (overMax || !pastPlot(inp.plot, r))),
        format: inp.axisFormat,
        position: pos(undefined),
        barDir: inp.barDir,
        font: labelFont(dl!, inp.theme),
        measure: inp.measure,
        bounds: labelBounds,
        clustered: inp.grouping === 'clustered',
        label: (r) =>
          pointLabel(dl, r.category, { range: s.labelRange?.[r.category] ?? undefined, series: s.name, category: String(s.categories[r.category] ?? ''), value: r.value }, inp.axisFormat, inp.theme, s.color, pos, labelWrap),
      }),
    )
  })
  return out
}

// ── line/area helpers ──────────────────────────────────────



/**
 * A series' marker. PowerPoint's automatic marker is keyed by the series'
 * `c:idx` across the whole chart (not its position within the plot): the
 * symbol cycles diamond, square, triangle …, and with no marker `spPr` it is
 * filled and outlined (0.75 pt) in the automatic colour of that `c:idx` (the
 * accent), whatever colour the series' own line has.
 */
function resolveMarker(s: ResolvedSeries, _si: number, theme: ChartTheme): MarkerStyle {
  const m = s.marker
  const auto = seriesColor(theme, s.idx)
  const fill = m?.fill && typeof m.fill === 'object' ? resolveColor(theme, m.fill.color) : auto
  return {
    symbol: (m?.symbol as MarkerStyle['symbol']) ?? autoMarker(s.idx),
    // PowerPoint's automatic marker: 7 pt, filled and outlined in the series colour
    size: m?.size ?? 7,
    fill,
    line: m?.line ? (resolveLine(m.line, fill, theme, 0.75) ?? null) : { paint: { kind: 'solid', color: fill }, width: 0.75 },
  }
}

/**
 * Per-series value lists ready to plot: raw for `standard`, running cumulative
 * for `stacked`, running cumulative fraction for `percentStacked`. A blank cell
 * contributes 0 to the running total and stays `null` in the output (a gap)
 * unless `dispBlanksAs: 'zero'`.
 */
function stackLines(
  series: ResolvedSeries[],
  grouping: 'standard' | 'stacked' | 'percentStacked',
  blanks: 'gap' | 'zero' | 'span',
): (number | null)[][] {
  const rows = series.map((s) => s.values)
  const n = rows.reduce((m, r) => Math.max(m, r.length), 0)
  const zero = blanks === 'zero'

  if (grouping === 'standard') {
    return rows.map((r) =>
      Array.from({ length: n }, (_, i) => {
        const v = r[i]
        return v != null && Number.isFinite(v) ? v : zero ? 0 : null
      }),
    )
  }

  const totals =
    grouping === 'percentStacked'
      ? Array.from(
          { length: n },
          (_, i) =>
            rows.reduce(
              (s, r) => s + (Number.isFinite(r[i] as number) ? Math.abs(r[i] as number) : 0),
              0,
            ) || 1,
        )
      : null

  const acc = new Array<number>(n).fill(0)
  return rows.map((r) =>
    Array.from({ length: n }, (_, i) => {
      const raw = r[i]
      const has = raw != null && Number.isFinite(raw)
      acc[i] += has ? (totals ? (raw as number) / totals[i] : (raw as number)) : 0
      return !has && !zero ? null : acc[i]
    }),
  )
}
