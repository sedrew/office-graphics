/**
 * axis.test.ts — M3: value extent, number formatting, axis resolution.
 */
import { describe, test, expect } from 'vitest'
import { valueExtent } from '@office-graphics/core/geometry/domain.js'
import { makeFormatter } from '../src/format.js'
import { resolveAxes } from '../src/resolve-axes.js'
import { DEFAULT_THEME } from '../src/theme.js'
import type { BarPlot, LinePlot } from '../src/spec.js'

describe('valueExtent', () => {
  test('clustered → min/max of individual values', () => {
    expect(valueExtent([[3, 8], [1, 5]], 'clustered')).toEqual([1, 8])
  })

  test('stacked → per-category signed sums', () => {
    expect(valueExtent([[3, 4], [2, 6]], 'stacked')).toEqual([0, 10])
  })

  test('stacked with negatives splits up/down', () => {
    const [lo, hi] = valueExtent([[5, -2], [3, -4]], 'stacked')
    expect(lo).toBe(-6)
    expect(hi).toBe(8)
  })

  test('percentStacked → fractions within [-1, 1]', () => {
    const [lo, hi] = valueExtent([[1, 1], [3, 9]], 'percentStacked')
    expect(lo).toBe(0)
    expect(hi).toBeCloseTo(1, 9)
  })

  test('empty / all-null → [0, 1]', () => {
    expect(valueExtent([], 'clustered')).toEqual([0, 1])
    expect(valueExtent([[null, null]], 'clustered')).toEqual([0, 1])
  })
})

describe('makeFormatter', () => {
  test('general trims trailing zeros, no grouping', () => {
    const f = makeFormatter('general')
    expect(f(1000)).toBe('1000')
    expect(f(1.5)).toBe('1.5')
    expect(f(0.30000000000000004)).toBe('0.3')
  })
  test('int / thousands group', () => {
    expect(makeFormatter('int')(12345.7)).toBe('12,346')
    expect(makeFormatter('thousands')(1234567)).toBe('1,234,567')
  })
  test('percent multiplies by 100', () => {
    expect(makeFormatter('percent')(0.25)).toBe('25%')
    expect(makeFormatter('percent')(0.5)).toBe('50%')
  })
  test('float2 / currency fixed decimals', () => {
    expect(makeFormatter('float2')(3.14159)).toBe('3.14')
    expect(makeFormatter('currency')(1200)).toBe('$1,200.00')
  })
})

const barPlot = (over: Partial<BarPlot> = {}): BarPlot => ({
  type: 'bar',
  barDir: 'col',
  grouping: 'clustered',
  series: [
    { tx: 'A', val: [10, 20, 15, 30] },
    { tx: 'B', val: [12, 18, 22, 25] },
  ],
  ...over,
})

describe('resolveAxes', () => {
  test('bar: value axis includes zero, nice ticks, category axis from categories', () => {
    const { value, category } = resolveAxes(
      barPlot(),
      [],
      [
        [10, 20, 15, 30],
        [12, 18, 22, 25],
      ],
      ['Q1', 'Q2', 'Q3', 'Q4'],
      DEFAULT_THEME,
    )
    expect(value).not.toBeNull()
    expect(value!.domain[0]).toBe(0)
    expect(value!.domain[1]).toBeGreaterThanOrEqual(30)
    expect(value!.ticks[0]).toBe(0)
    // major gridlines ON by default for the value axis
    expect(value!.majorGrid).not.toBeNull()
    expect(value!.minorGrid).toBeNull()
    expect(value!.vertical).toBe(true)

    expect(category!.categories).toEqual(['Q1', 'Q2', 'Q3', 'Q4'])
    expect(category!.crossBetween).toBe('between') // bars
    expect(category!.majorGrid).toBeNull()
  })

  test('explicit scaling.min/max/majorUnit override the nice domain', () => {
    const { value } = resolveAxes(
      barPlot(),
      [{ id: 1, kind: 'val', axPos: 'l', scaling: { min: 0, max: 40 }, majorUnit: 20 }],
      [[10, 20, 15, 30]],
      ['Q1', 'Q2', 'Q3', 'Q4'],
      DEFAULT_THEME,
    )
    expect(value!.domain).toEqual([0, 40])
    expect(value!.ticks).toEqual([0, 20, 40])
  })

  test('line: crossBetween defaults to between (points mid-band, as PowerPoint), value axis does not force zero', () => {
    const line: LinePlot = {
      type: 'line',
      grouping: 'standard',
      series: [{ tx: 'A', val: [130, 140, 135, 150] }],
    }
    const { value, category } = resolveAxes(line, [], [[130, 140, 135, 150]], ['a', 'b', 'c', 'd'], DEFAULT_THEME)
    expect(category!.crossBetween).toBe('between')
    // only an area chart anchors its points on the category boundaries
    const area = resolveAxes({ type: 'area', grouping: 'standard', series: line.series }, [], [[130, 140, 135, 150]], ['a', 'b', 'c', 'd'], DEFAULT_THEME)
    expect(area.category!.crossBetween).toBe('midCat')
    // Excel/PowerPoint keeps min at 0 while Ymin ≤ 5/6·Ymax; here 130 > 125 so
    // the axis floats up off zero.
    expect(value!.domain[0]).toBeGreaterThan(0)
  })

  test('percentStacked → percent formatter, domain within [0,1]', () => {
    const { value } = resolveAxes(
      barPlot({ grouping: 'percentStacked' }),
      [],
      [
        [1, 1, 1, 1],
        [3, 9, 4, 6],
      ],
      ['Q1', 'Q2', 'Q3', 'Q4'],
      DEFAULT_THEME,
    )
    expect(value!.domain[1]).toBeLessThanOrEqual(1)
    expect(value!.format(0.25)).toBe('25%')
  })

  test('pie → no axes', () => {
    const { value, category } = resolveAxes(
      { type: 'pie', series: [{ val: [1, 2, 3] }] } as any,
      [],
      [[1, 2, 3]],
      ['a', 'b', 'c'],
      DEFAULT_THEME,
    )
    expect(value).toBeNull()
    expect(category).toBeNull()
  })
})
