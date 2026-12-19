/**
 * axes-extra.test.ts — c:catAx / c:valAx / c:dateAx details: crossings,
 * tickLblPos, minor ticks, log scale, display units, label offset / align /
 * skip, multi-level and date categories, invertIfNegative. Geometry measured on
 * PowerPoint 16.93 (`tests/three-d`, set `axes`).
 */
import { describe, test, expect } from 'vitest'
import { renderChartSVG, type Axis, type ChartSpec } from '../src/index.js'
import { resolveChart } from '../src/resolve.js'
import { compileFormat } from '../src/numfmt.js'
import { timeSlots, toSerial } from '@office-graphics/core/geometry/time.js'

type Opts = { cat?: Partial<Axis>; val?: Partial<Axis>; vals?: number[]; extra?: Partial<ChartSpec>; type?: 'bar' | 'line' }
const spec = (o: Opts = {}): ChartSpec => ({
  categories: ['North', 'South', 'East', 'West'],
  plotArea: {
    plots: [
      o.type === 'line'
        ? { type: 'line', grouping: 'standard', axIds: [0, 1], series: [{ tx: 'S', val: o.vals ?? [42, 31, 27, 18] }] }
        : { type: 'bar', barDir: 'col', grouping: 'clustered', axIds: [0, 1], series: [{ tx: 'S', val: o.vals ?? [42, 31, 27, 18], invertIfNegative: true }] },
    ],
    axes: [
      { id: 0, kind: 'cat', axPos: 'b', crossAx: 1, ...o.cat } as Axis,
      { id: 1, kind: 'val', axPos: 'l', crossAx: 0, majorGridlines: {}, ...o.val } as Axis,
    ],
  },
  legend: false,
  title: false,
  ...o.extra,
})
const render = (s: ChartSpec) => renderChartSVG(s, { width: 432, height: 324, debug: true })
const plot = (s: ChartSpec) => render(s).layout!.plotArea!
const svg = (s: ChartSpec) => render(s).svg
const axes = (s: ChartSpec) => resolveChart(s, { width: 432, height: 324 }).axes
/** y of the category axis line. */
const catLineY = (out: string) => Number(/id="axis-line-category"[^>]*y1="([\d.]+)"/.exec(out)?.[1] ?? /<line[^>]*y1="([\d.]+)"[^>]*id="axis-line-category"/.exec(out)?.[1])
const valLineX = (out: string) => Number(/<line x1="([\d.]+)"[^>]*id="axis-line-value"/.exec(out)?.[1] ?? /id="axis-line-value"[^>]*x1="([\d.]+)"/.exec(out)?.[1])

describe('crossings', () => {
  test('catAx crosses=max: the category axis and its labels go to the top, bars hang from it', () => {
    const p0 = plot(spec())
    const p = plot(spec({ cat: { crosses: 'max' } }))
    expect(p.y).toBeGreaterThan(p0.y + 10) // the top gutter now holds the labels
    expect(p.y + p.h).toBeGreaterThan(p0.y + p0.h + 10) // and the bottom one is gone
    // the line is snapped to a pixel centre (`crisp`: round + 0.5) — within 1 pt of the plot edge
    expect(Math.abs(catLineY(svg(spec({ cat: { crosses: 'max' } }))) - p.y)).toBeLessThanOrEqual(1)
  })
  test('catAx crossesAt: bars grow from the crossing value, below it they are inverted', () => {
    const out = svg(spec({ cat: { crossesAt: 20 } }))
    const a = axes(spec({ cat: { crossesAt: 20 } }))
    expect(a.category!.crossValue).toBe(20)
    // the West bar (18 < 20) is white with a dark outline
    expect(out).toMatch(/fill="#FFFFFF" stroke="#000000"/)
  })
  test('autoZero with negatives: the category axis sits at 0 inside the plot, no bottom gutter', () => {
    const p0 = plot(spec())
    const p = plot(spec({ vals: [42, -31, 27, -18] }))
    expect(p.h).toBeGreaterThan(p0.h + 10)
    const y = catLineY(svg(spec({ vals: [42, -31, 27, -18] })))
    expect(y).toBeGreaterThan(p.y + 10)
    expect(y).toBeLessThan(p.y + p.h - 10)
  })
  test('valAx crosses=max: the value axis goes to the right, labels after it', () => {
    const s = spec({ val: { crosses: 'max' } })
    const p = plot(s)
    expect(Math.abs(valLineX(svg(s)) - (p.x + p.w))).toBeLessThan(1.5)
    expect(p.x).toBeLessThan(plot(spec()).x - 10)
  })
  test('axPos alone does not move an axis (Office ignores it)', () => {
    expect(axes(spec({ cat: { axPos: 't' } })).category!.crossValue).toBe(0)
  })
})

describe('tickLblPos', () => {
  test('high: category labels on top, value labels on the right', () => {
    const p0 = plot(spec())
    const p = plot(spec({ cat: { tickLblPos: 'high' }, val: { tickLblPos: 'high' } }))
    expect(p.y).toBeGreaterThan(p0.y + 10)
    expect(p.x).toBeLessThan(p0.x - 10)
  })
  test('low with negatives: labels at the plot bottom while the axis line stays at 0', () => {
    const s = spec({ vals: [42, -31, 27, -18], cat: { tickLblPos: 'low' } })
    const p = plot(s)
    const out = svg(s)
    const y = catLineY(out)
    expect(y).toBeLessThan(p.y + p.h - 10)
    const label = /translate\([\d.]+ ([\d.]+)\)"[^>]*><text[^>]*>North</.exec(out)!
    expect(Number(label[1])).toBeGreaterThan(p.y + p.h)
  })
})

describe('ticks', () => {
  test('minor tick marks every major / 5 unless minorUnit says otherwise', () => {
    const n = (s: ChartSpec) => (svg(s).match(/data-role="minor-tick"/g) ?? []).length
    const five = n(spec({ val: { minorTickMark: 'out', majorUnit: 10, scaling: { max: 50 } } }))
    expect(five).toBe(20) // 5 intervals × 4 minor ticks
    expect(n(spec({ val: { minorTickMark: 'out', majorUnit: 10, minorUnit: 5, scaling: { max: 50 } } }))).toBe(5)
  })
  test('tickLblSkip / tickMarkSkip thin the labels and the ticks', () => {
    const cats = ['C1', 'C2', 'C3', 'C4', 'C5', 'C6', 'C7', 'C8']
    const s = spec({ vals: [5, 7, 3, 8, 6, 9, 4, 7], extra: { categories: cats }, cat: { tickLblSkip: 2, tickMarkSkip: 2 } })
    const out = svg(s)
    expect(out).toContain('>C1<')
    expect(out).not.toContain('>C2<')
    expect(out).toContain('>C7<')
    expect((out.match(/data-role="tick" data-axis="category"/g) ?? []).length).toBe(5) // boundaries 0,2,4,6,8
  })
})

describe('scale + labels', () => {
  test('log axis: whole powers of the base, ticks at each power', () => {
    const a = axes(spec({ type: 'line', vals: [3, 40, 550, 7200], val: { scaling: { logBase: 10 } } })).value!
    expect(a.domain).toEqual([1, 10000])
    expect(a.ticks).toEqual([1, 10, 100, 1000, 10000])
  })
  test('dispUnits thousands: values divided, a bold caption in its own band', () => {
    const s = spec({ vals: [12500, 48300, 30750, 91200], val: { dispUnits: { unit: 'thousands', label: true } } })
    const out = svg(s)
    expect(out).toContain('>90<')
    expect(out).not.toContain('>90000<')
    expect(out).toMatch(/font-weight:bold[^>]*>Thousands</)
    expect(plot(s).x).toBeGreaterThan(plot(spec({ vals: [12500, 48300, 30750, 91200] })).x - 15)
  })
  test('a [Red] number format colours the negative value labels', () => {
    const out = svg(spec({ vals: [42, -31, 27, -18], val: { numFmt: { formatCode: '0;[Red]-0' } } }))
    expect(out).toMatch(/fill="#FF0000"[^>]*>-20</)
  })
  test('lblOffset moves the labels away: +3 pt per extra 100 %', () => {
    expect(plot(spec()).h - plot(spec({ cat: { lblOffset: 300 } })).h).toBeCloseTo(6, 0)
  })
  test('lblAlgn l: a label sits at the start of its slot', () => {
    const x = (s: ChartSpec) => Number(/translate\(([\d.]+) [\d.]+\)"[^>]*><text[^>]*>South</.exec(svg(s))![1])
    expect(x(spec({ cat: { lblAlgn: 'l' } }))).toBeLessThan(x(spec()) - 20)
  })
  test('labels wider than their slot wrap', () => {
    const cats = ['A rather long name', 'Short', 'Another long category', 'X']
    const p0 = plot(spec({ extra: { categories: ['A', 'B', 'C', 'D'] } }))
    expect(plot(spec({ extra: { categories: cats } })).h).toBeLessThan(p0.h - 8)
  })
})

describe('category kinds', () => {
  test('multi-level: a group row under the leaves, separators through both rows', () => {
    const s = spec({ extra: { categories: ['a1', 'a2', 'b1', 'b2'], categoryLevels: [[{ idx: 0, v: 'Group A' }, { idx: 2, v: 'Group B' }]] } })
    const out = svg(s)
    expect(out).toContain('>Group A<')
    expect(out).toContain('data-level="1"')
    expect(plot(spec()).h - plot(s).h).toBeGreaterThan(15)
    // noMultiLvlLbl: leaves only
    const flat = { ...s, plotArea: { ...s.plotArea, axes: [{ ...s.plotArea.axes[0], noMultiLvlLbl: true }, s.plotArea.axes[1]] } }
    expect(svg(flat)).not.toContain('>Group A<')
  })
  test('date axis: one slot per month, empty months left blank, the line runs across them', () => {
    const s = spec({
      type: 'line',
      vals: [10, 14, 12, 18],
      extra: { categories: ['2024-01-15', '2024-02-15', '2024-03-15', '2024-06-15'] },
      cat: { kind: 'date', numFmt: { formatCode: 'mmm-yy' } },
    })
    const a = axes(s).category!
    expect(a.categories.length).toBe(6)
    expect(a.time!.slotOf).toEqual([0, 1, 2, 5])
    const out = svg(s)
    expect(out).toContain('>Apr-24<')
    expect((out.match(/data-role="line"/g) ?? []).length).toBeLessThanOrEqual(1)
  })
  test('timeSlots: base unit from the dates, majors every majorUnit', () => {
    const d = ['2024-03-01', '2024-03-02', '2024-03-04'].map((x) => toSerial(x)!)
    const t = timeSlots(d)
    expect(t.base).toBe('days')
    expect(t.filled).toEqual([true, true, false, true])
    const m = timeSlots(['2024-01-15', '2024-09-15'].map((x) => toSerial(x)!), { majorUnit: 2 })
    expect(m.base).toBe('months')
    expect(m.major).toEqual([0, 2, 4, 6, 8])
  })
  test('date formats render from serials', () => {
    expect(compileFormat('d-mmm')(toSerial('2024-03-09')!).text).toBe('9-Mar')
  })
})
