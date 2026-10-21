/**
 * paint/chart.ts — top-level paint pass.
 *
 * Order: measure title → measure legend (region below the title) → measure axis
 * gutters → `partition` carves the box → build scales → gridlines → [marks: M4]
 * → axes → title → legend. Draws against `Surface` only.
 */
import type { Box } from 'core/geometry/types.js'
import { partition } from 'core/geometry/partition.js'
import { linearScale, bandScale } from 'core/geometry/scale.js'
import type { MeasureText, MeasuredText } from '../measure/text.js'
import type { Surface } from '../surface/types.js'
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
  titleBand,
} from './parts/axis.js'
import { drawBars } from './marks/bar.js'
import { drawBarLabels, drawPointLabels, type LabelPos, type PointLabelPos, type BarLabelBox } from './parts/data-labels.js'
import type { BarRect } from 'core/geometry/band.js'
import { makeFormatter } from '../format.js'
import type { DataLabels } from '../spec.js'
import { drawPie } from './marks/pie.js'
import { drawLine, type MarkerStyle } from './marks/line.js'
import { drawArea } from './marks/area.js'
import { drawScatter, type ScatterSeriesDraw } from './marks/scatter.js'
import { drawRadar } from './marks/radar.js'
import { drawRadarGrid } from './parts/radar-grid.js'
import { radarGeometry } from 'core/geometry/radar.js'
import { DEFAULTS } from '../spec.js'
import type { Pt } from 'core/geometry/types.js'
import type { ChartTheme } from '../theme.js'
import { resolveColor } from '../theme.js'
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
// chartSpace padding (default 5): the title and the legend sit EDGE in from the
// chart edge, the plot (with its axis gutters) MARGIN in, and GAP separates
// title → plot and plot → legend.
const EDGE = 1
const MARGIN = 6
const GAP = 11

export function paintChart(model: ChartModel, surface: Surface, ctx: PaintCtx): void {
  // ── outer frame (the chart's own bounding box on the slide) ──
  const margin = model.frame?.margin ?? 0
  if (model.frame && (model.frame.fill || model.frame.stroke)) {
    const fw = model.frame.stroke?.width ?? 0
    const half = fw / 2
    surface.rect(
      { x: half, y: half, w: ctx.width - fw, h: ctx.height - fw },
      { fill: model.frame.fill ?? undefined, stroke: model.frame.stroke ?? undefined, r: model.frame.radius || undefined },
    )
  }

  const drawBox: Box = { x: margin, y: margin, w: ctx.width - 2 * margin, h: ctx.height - 2 * margin }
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
    // a band of 1.3·fontSize + 3 (each extra line adds 1.3·fontSize)
    const fs = model.title.runs[0]?.fontSize ?? DEFAULTS.titleFontSize
    const band = titleBand(fs) + (titleMeasured.lines - 1) * 1.3 * fs
    if (model.title.layout) {
      const tx = drawBox.x + model.title.layout.x * drawBox.w
      const ty = drawBox.y + model.title.layout.y * drawBox.h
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
  }

  // ── legend ─────────────────────────────────────────────
  let legendLayout: LegendLayout | null = null
  if (model.legend && model.legend.entries.length) {
    const region: Box = { x: contentX, y: contentY + titleHeight, w: contentW, h: contentH - titleHeight }
    legendLayout = layoutLegend(model.legend.entries, model.legend.pos, region, ctx.measure, model.theme)
  }

  // ── axis gutters ──────────────────────────────────────
  const horizontalBars = model.bar?.barDir === 'bar' && model.plotKind === 'bar'
  // cartesian column bar/line/area: value=left, category=bottom
  const va: ValueAxisLayout | null =
    model.axes.value && !horizontalBars
      ? layoutValueAxis(model.axes.value, ctx.measure, model.theme)
      : null
  const ca: CategoryAxisLayout | null =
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
  const overhang = horizontalBars
    ? lastHalf(vah)
    : sx
      ? lastHalf(sx)
      : ca && model.axes.category?.crossBetween !== 'between'
        ? lastHalf(ca)
        : 0

  const vAxis = !horizontalBars ? (model.axes.value ?? model.axes.xy?.y) : null
  const vAxisFs =
    vAxis && vAxis.labelPos !== 'none'
      ? (vAxis.tickLabel?.fontSize ?? model.theme.fontSize ?? DEFAULTS.axisFontSize)
      : null

  const manual = model.plotAreaLayout
  const lp = legendLayout && model.legend ? model.legend.pos : null
  const { chartArea, plotArea: autoPlot } = partition({
    drawBox,
    borderWidth: borderW,
    padding: PAD + MARGIN,
    titleHeight,
    // the legend block sits EDGE from the chart edge, GAP from the plot
    legend: legendLayout && lp ? { size: EDGE + legendLayout.size + GAP - MARGIN, pos: lp } : null,
    // a manual plot box owns its own placement — don't also reserve gutters
    gutters: manual
      ? undefined
      : {
          left: (va?.gutter ?? 0) + (sy?.gutter ?? 0) + (cav?.gutter ?? 0),
          right: v2 ? v2.gutter : overhang,
          // the top label of a vertical value axis sticks up half its height;
          // PowerPoint absorbs 6 pt of that and reserves the rest
          top: vAxisFs != null ? Math.max(0, vAxisFs / 2 - 6) : 0,
          bottom: (ca?.gutter ?? 0) + (sx?.gutter ?? 0) + (vah?.gutter ?? 0),
        },
  })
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
            : { x: contentX + contentW - EDGE - blockW, y: cy, w: blockW, h: blockH }
  }
  const titleBox: Box | null = titleTight
  // pie / doughnut: PowerPoint's plot area is the largest centred SQUARE
  const round = model.plotKind === 'pie' || model.plotKind === 'doughnut'
  // … shrunk by 1.15 when data labels sit outside the slices — regardless of how
  // long the labels are (464 → 403.3, 440.1 → 382.4, 496.4 → 431.6 measured).
  // Centre / inside-end labels leave it alone.
  const pdl = model.pie?.dLbls
  const pieLabels =
    !!pdl && !!(pdl.showVal || pdl.showPercent || pdl.showCatName || pdl.showSerName) && pdl.position !== 'ctr' && pdl.position !== 'inEnd'
  const side = Math.min(autoPlot.w, autoPlot.h) / (pieLabels ? 1.15 : 1)
  // radar: the same centred square, inset on every side for the category labels
  // (10.25 pt at 12 pt labels → 0.854·fontSize); the outer ring touches it
  const radarInset = model.radar ? 0.854 * (model.theme.fontSize ?? DEFAULTS.axisFontSize) : 0
  const rSide = Math.max(0, Math.min(autoPlot.w, autoPlot.h) - 2 * radarInset)
  const radarPlot: Box = { x: autoPlot.x + (autoPlot.w - rSide) / 2, y: autoPlot.y + (autoPlot.h - rSide) / 2, w: rSide, h: rSide }
  const squarePlot: Box = { x: autoPlot.x + (autoPlot.w - side) / 2, y: autoPlot.y + (autoPlot.h - side) / 2, w: side, h: side }
  const plotArea = manual
    ? {
        x: drawBox.x + manual.x * drawBox.w,
        y: drawBox.y + manual.y * drawBox.h,
        w: manual.w * drawBox.w,
        h: manual.h * drawBox.h,
      }
    : round
      ? squarePlot
      : model.radar
        ? radarPlot
        : autoPlot

  // ── chartSpace frame ───────────────────────────────────
  if (model.chartSpace.fill || model.chartSpace.stroke) {
    const half = borderW / 2
    surface.rect(
      { x: chartArea.x + half, y: chartArea.y + half, w: chartArea.w - borderW, h: chartArea.h - borderW },
      {
        fill: model.chartSpace.fill ?? undefined,
        stroke: model.chartSpace.stroke ?? undefined,
        r: model.chartSpace.radius || undefined,
      },
    )
  }

  // ── plotArea (fill only; the axes provide the visible frame) ─
  surface.layer('plot-frame', () => {
    surface.rect(
      plotArea,
      { fill: model.theme.plotFill ? { kind: 'solid', color: model.theme.plotFill } : undefined },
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
    surface.layer('marks', () => drawPie(model, surface, plotArea, ctx.measure))
  }

  // ── radar (polar, no cartesian axes) ───────────────────
  else if (model.radar) {
    paintRadar(model, surface, plotArea, ctx.measure)
  }

  // ── scatter / bubble (two value axes) ──────────────────
  else if (model.axes.xy && model.scatter && sy && sx) {
    paintScatter(model, surface, plotArea, sy, sx)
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
    const valScale = linearScale(value.domain, yRange)
    const val2Scale = value2 ? linearScale(value2.domain, yRange) : valScale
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
      for (const rp of model.plots) {
        const axis = rp.secondary && value2 ? value2 : value
        const scale = rp.secondary && value2 ? val2Scale : valScale
        if (rp.kind === 'bar')
          drawColBarPlot(surface, plotArea, rp, scale, axis, ctx.measure, model.theme, ctx.dump)
        else if (rp.kind === 'line')
          drawColLinePlot(surface, plotArea, rp, scale, anchors, model.dispBlanksAs, model.theme, axis, ctx.measure)
        else drawColAreaPlot(surface, plotArea, rp, scale, axis, anchors, model.dispBlanksAs)
      }
    })

    surface.layer('category-axis', () =>
      drawCategoryAxis(
        surface,
        cat,
        plotArea,
        anchors,
        boundaries,
        manual ? wrapRotatedCategoryLabels(cat, ca, plotArea, drawBox.y + drawBox.h, ctx.measure) : ca,
      ),
    )
    if (va) surface.layer('value-axis', () => drawValueAxis(surface, value, plotArea, valScale, va))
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
    if (at)
      surface.layer('title', () =>
        surface.text(titleMeasured.layout, at, undefined, { role: 'title' }),
      )
  }

  // ── legend ─────────────────────────────────────────────
  if (legendLayout && legendBox && model.legend) {
    surface.layer('legend', () => drawLegend(surface, legendLayout, legendBox))
  }
}

// ── scatter / bubble ───────────────────────────────────────

function paintScatter(
  model: ChartModel,
  surface: Surface,
  plot: Box,
  syLayout: ValueAxisLayout,
  sxLayout: ReturnType<typeof layoutValueAxisH>,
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
    const maxR = (Math.min(plot.w, plot.h) * 0.12 * sc.bubbleScale) / 100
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
    }
  })

  surface.layer('marks', () => drawScatter(surface, plot, draw))
  surface.layer('category-axis', () => drawValueAxisH(surface, xAxis, plot, xScale, sxLayout))
  surface.layer('value-axis', () => drawValueAxis(surface, yAxis, plot, yScale, syLayout))
}

// ── column plot painters (single-plot + combo) ────────────

function baselineY(plot: Box, scale: (v: number) => number, domainMin: number): number {
  return Math.max(plot.y, Math.min(plot.y + plot.h, scale(Math.max(domainMin, 0))))
}

function drawColBarPlot(
  surface: Surface,
  plot: Box,
  rp: ResolvedPlot,
  scale: (v: number) => number,
  axis: ResolvedValueAxis,
  measure: MeasureText,
  theme: ChartTheme,
  dump?: LayoutDump,
): void {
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
    baseline: baselineY(plot, scale, axis.domain[0]),
    annotate: true,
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
): void {
  const l = rp.line!
  const stacked = stackLines(rp.series, l.grouping, dispBlanksAs)
  const markers = rp.series.map((s, si) => (l.marker || s.marker ? resolveMarker(s, si, theme) : null))
  rp.series.forEach((s, si) => {
    const pts = stacked[si].map((v, i) => (v == null ? null : ({ x: anchors[i], y: scale(v) } as Pt)))
    drawLine(surface, {
      plot,
      points: pts,
      color: s.color,
      width: s.line?.width ?? 2.25,
      dash: s.line?.dash,
      smooth: s.smooth ?? l.smooth,
      connectGaps: dispBlanksAs === 'span',
      marker: markers[si],
    })
  })
  // labels over every line of the plot; a series' own `dLbls` overrides the plot's
  rp.series.forEach((s, si) => {
    const dl = s.dLbls ?? l.dLbls
    if (!dl || !(dl.showVal || dl.showPercent)) return
    const m = markers[si]
    drawPointLabels(surface, {
      points: stacked[si].flatMap((v, i) =>
        v == null || s.values[i] == null ? [] : [{ series: si, category: i, value: s.values[i]!, x: anchors[i], y: scale(v) }],
      ),
      format: dl.numFmt ? makeFormatter(dl.numFmt) : axis.format,
      position: POINT_POS.has(dl.position as PointLabelPos) ? (dl.position as PointLabelPos) : 'r',
      font: labelFont(dl, theme),
      measure,
      offset: m && m.symbol !== 'none' ? m.size / 2 : 0,
      rotation: dl.txPr?.rotation,
    })
  })
}

const POINT_POS = new Set<PointLabelPos>(['ctr', 't', 'b', 'l', 'r'])
const BAR_POS = new Set<LabelPos>(['ctr', 'inEnd', 'inBase', 'outEnd', 'bestFit'])

function labelFont(dl: DataLabels, theme: ChartTheme) {
  return {
    fontFamily: dl.txPr?.fontFamily ?? theme.fontFamily,
    fontSize: dl.txPr?.fontSize ?? (theme.fontSize ?? DEFAULTS.labelFontSize),
    bold: dl.txPr?.bold,
    italic: dl.txPr?.italic,
    color: dl.txPr?.color ?? theme.fontColor,
  }
}

function drawColAreaPlot(
  surface: Surface,
  plot: Box,
  rp: ResolvedPlot,
  scale: (v: number) => number,
  axis: ResolvedValueAxis,
  anchors: number[],
  dispBlanksAs: 'gap' | 'zero' | 'span',
): void {
  const a = rp.area!
  const stacked = stackLines(rp.series, a.grouping, dispBlanksAs)
  const baseY = baselineY(plot, scale, axis.domain[0])
  const stackedMode = a.grouping !== 'standard'
  let prev: Pt[] | number = baseY
  rp.series.forEach((s, si) => {
    const upper = stacked[si]
      .map((v, i) => (v == null ? null : ({ x: anchors[i], y: scale(v) } as Pt)))
      .filter((p): p is Pt => p != null)
    drawArea(surface, {
      plot,
      upper,
      lower: stackedMode ? prev : baseY,
      color: s.color,
      // a gradient or an explicit alpha is used as is; a plain color keeps the default translucency
      fill: s.ownFill && (s.fill.kind === 'linear' || s.fill.alpha != null) ? s.fill : undefined,
      smooth: false,
      alpha: stackedMode ? 1 : 0.75,
      lineWidth: 1.5,
    })
    if (stackedMode) prev = upper
  })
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
  const valScale = linearScale(
    value.domain,
    value.reversed ? [plot.x + plot.w, plot.x] : [plot.x, plot.x + plot.w],
  )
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

  const baseline = Math.max(
    plot.x,
    Math.min(plot.x + plot.w, valScale(Math.max(value.domain[0], 0))),
  )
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
    })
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

  surface.layer('value-axis', () => drawValueAxisH(surface, value, plot, valScale, vah))
  surface.layer('category-axis', () => drawCategoryAxisV(surface, cat, plot, anchors, boundaries, cav))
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
  const tickLabels = r.ticks.map((t) => measure([{ text: r.format(t), ...font }]))
  const size = Math.min(plot.w, plot.h)
  const radius = size / 2 // the plot square is already inset for the labels
  const geo = radarGeometry({
    cx: plot.x + plot.w / 2,
    cy: plot.y + plot.h / 2,
    radius,
    domain: r.domain,
    count: model.categories.length,
  })

  surface.layer('radar-grid', () =>
    drawRadarGrid(surface, geo, {
      ticks: r.ticks,
      grid: r.grid,
      categoryLabels: catLabels,
      tickLabels,
    }),
  )
  surface.layer('marks', () =>
    drawRadar(
      surface,
      geo,
      model.series.map((s) => ({ values: s.values, color: s.color })),
      r.style,
    ),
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
  inp.series.forEach((s, si) => {
    const dl = s.dLbls ?? inp.plotDl
    if (!dl || !(dl.showVal || dl.showPercent)) return
    out.push(
      ...drawBarLabels(surface, {
        plot: inp.plot,
        rects: inp.rects.filter((r) => r.series === si && s.pointFills?.[r.category] !== null),
        format: dl.numFmt ? makeFormatter(dl.numFmt) : inp.axisFormat,
        position: BAR_POS.has(dl.position as LabelPos) ? (dl.position as LabelPos) : inp.grouping === 'clustered' ? 'outEnd' : 'ctr',
        barDir: inp.barDir,
        font: labelFont(dl, inp.theme),
        measure: inp.measure,
        rotation: dl.txPr?.rotation,
      }),
    )
  })
  return out
}

// ── line/area helpers ──────────────────────────────────────

const MARKER_CYCLE: MarkerStyle['symbol'][] = ['circle', 'square', 'triangle', 'diamond', 'x', 'plus']

function resolveMarker(s: ResolvedSeries, si: number, theme: ChartTheme): MarkerStyle {
  const m = s.marker
  const fill = m?.fill && typeof m.fill === 'object' ? resolveColor(theme, m.fill.color) : s.color
  return {
    symbol: (m?.symbol as MarkerStyle['symbol']) ?? MARKER_CYCLE[si % MARKER_CYCLE.length],
    // PowerPoint's automatic marker: 7 pt, filled and outlined in the series colour
    size: m?.size ?? 7,
    fill,
    line: { paint: { kind: 'solid', color: fill }, width: 0.75 },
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
