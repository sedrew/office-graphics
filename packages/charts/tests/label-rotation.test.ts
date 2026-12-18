/**
 * label-rotation.test.ts — `txPr.rotation` on tick / data labels, line point labels.
 */
import { describe, test, expect } from 'vitest'
import { renderChartSVG, type ChartSpec } from '../src/index.js'
import { mockMeasure, type MeasureOpts, type MeasureText } from '../src/measure/text.js'

const spec = (
  opts: { catRot?: number; valRot?: number; barRot?: number; linePos?: 't' | 'b' | 'l' | 'r'; barDir?: 'col' | 'bar' } = {},
): ChartSpec => ({
  categories: ['North', 'South', 'East'],
  plotArea: {
    plots: [
      {
        type: 'bar',
        barDir: opts.barDir ?? 'col',
        grouping: 'clustered',
        axIds: [0, 1],
        series: [{ tx: 'Sales', val: [0.4, 0.6, 0.8] }],
        dLbls: { showVal: true, numFmt: 'percent', position: 'inBase', txPr: { rotation: opts.barRot } },
      },
      {
        type: 'line',
        grouping: 'standard',
        axIds: [0, 1],
        series: [{ tx: 'Target', val: [0.5, null, 0.7] }],
        ...(opts.linePos ? { dLbls: { showVal: true, numFmt: 'percent', position: opts.linePos } } : {}),
      },
    ],
    axes: [
      { id: 0, kind: 'cat', axPos: opts.barDir === 'bar' ? 'l' : 'b', crossAx: 1, txPr: { rotation: opts.catRot } },
      { id: 1, kind: 'val', axPos: opts.barDir === 'bar' ? 'b' : 'l', crossAx: 0, scaling: { min: 0, max: 1 }, txPr: { rotation: opts.valRot } },
    ],
  },
  legend: false,
})

const render = (s: ChartSpec) => renderChartSVG(s, { width: 400, height: 300 }).svg
const plot = (s: ChartSpec) => renderChartSVG(s, { width: 400, height: 300, debug: true }).layout!.plotArea!
const rotations = (svg: string, deg: number) => svg.split(`rotate(${deg})`).length - 1

describe('label rotation', () => {
  test('no rotation by default', () => {
    expect(rotations(render(spec()), -90)).toBe(0)
  })

  test('category tick labels turn by the axis txPr rotation', () => {
    expect(rotations(render(spec({ catRot: -90 })), -90)).toBe(3)
  })

  test('bar data labels turn by the labels txPr rotation', () => {
    expect(rotations(render(spec({ barRot: -90 })), -90)).toBe(3)
  })

  test('a rotated category axis reserves the labels’ rotated height', () => {
    expect(plot(spec({ catRot: -90 })).h).toBeLessThan(plot(spec()).h)
  })

  test('value tick labels turn by the axis txPr rotation, the gutter fits their rotated width', () => {
    // 0 … 1 by 0.2
    expect(rotations(render(spec({ valRot: -45 })), -45)).toBe(6)
    // vertical labels are only a line wide
    expect(plot(spec({ valRot: -90 })).x).toBeLessThan(plot(spec()).x)
  })

  test('horizontal bars: the vertical category axis and the horizontal value axis turn too', () => {
    expect(rotations(render(spec({ barDir: 'bar', catRot: -45 })), -45)).toBe(3)
    expect(rotations(render(spec({ barDir: 'bar', valRot: 30 })), 30)).toBeGreaterThan(3)
    expect(plot(spec({ barDir: 'bar', valRot: -90 })).h).toBeLessThan(plot(spec({ barDir: 'bar' })).h)
  })
})

describe('rotated labels under a manual plot', () => {
  const manual = (name: string): ChartSpec => {
    const s = spec({ catRot: -90 })
    return { ...s, categories: [name, 'B', 'C'], plotArea: { ...s.plotArea, layout: { x: 0.1, y: 0.05, w: 0.85, h: 0.6 } } }
  }
  // which texts were measured with a wrap width, and how
  const wrapped = (s: ChartSpec) => {
    const calls: { text: string; opts?: MeasureOpts }[] = []
    const measure: MeasureText = (runs, opts) => {
      calls.push({ text: runs.map((r) => r.text).join(''), opts })
      return mockMeasure(runs, opts)
    }
    renderChartSVG(s, { width: 400, height: 300, measure })
    return calls.filter((c) => c.opts?.maxWidth !== undefined)
  }

  test('a label that fits stays on one line', () => {
    expect(wrapped(manual('Short'))).toEqual([])
  })

  test('a label longer than the room below the plot wraps there, lines ending at the axis', () => {
    const [call] = wrapped(manual('A very long category name that cannot fit below'))
    expect(call.text).toBe('A very long category name that cannot fit below')
    expect(call.opts!.maxWidth).toBeLessThan(300 * 0.35)
    expect(call.opts!.align).toBe('r')
  })
})

describe('line point labels', () => {
  test('none without dLbls on the line', () => {
    expect(render(spec())).not.toContain('>50%<')
  })

  test('one label per non-blank point, above it for t, below for b', () => {
    // the label group's translate(x y) — y of the text block's top
    const y = (svg: string) => Number(/translate\([\d.]+ ([\d.]+)\)"><text[^>]*>50%</.exec(svg)![1])
    const above = render(spec({ linePos: 't' }))
    const below = render(spec({ linePos: 'b' }))
    expect(above).toContain('>50%<')
    expect(above).toContain('>70%<')
    expect(y(above)).toBeLessThan(y(below))
  })
})
