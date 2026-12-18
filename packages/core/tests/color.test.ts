/**
 * color.test.ts — DrawingML colour resolution against PowerPoint 16.93.
 *
 * Every colour element and all 28 transforms, written as the exact XML
 * `toOoxmlColor` produces into a python-pptx deck (its theme: Office 2007),
 * exported to PDF by PowerPoint; `ppt` is the pixel PowerPoint painted
 * (a translucent colour composited over white).
 */
import { describe, test, expect } from 'vitest'
import { resolveColorSpec, toOoxmlColor, normalizeColor, officeGradientStops, type ColorSpec } from '../src/color/index.js'

const THEME = {"dk1": "#000000", "lt1": "#FFFFFF", "dk2": "#1F497D", "lt2": "#EEECE1", "accent1": "#4F81BD", "accent2": "#C0504D", "accent3": "#9BBB59", "accent4": "#8064A2", "accent5": "#4BACC6", "accent6": "#F79646", "hlink": "#0000FF", "folHlink": "#800080"}

const CASES: [string, ColorSpec, string][] = [
  ["bg1", {"scheme": "bg1"}, '#FFFFFF'],
  ["tx1", {"scheme": "tx1"}, '#000000'],
  ["bg2", {"scheme": "bg2"}, '#EEECE1'],
  ["tx2", {"scheme": "tx2"}, '#1F497D'],
  ["accent1", {"scheme": "accent1"}, '#4F81BD'],
  ["accent2", {"scheme": "accent2"}, '#C0504D'],
  ["accent3", {"scheme": "accent3"}, '#9BBB59'],
  ["accent4", {"scheme": "accent4"}, '#8064A2'],
  ["accent5", {"scheme": "accent5"}, '#4BACC6'],
  ["accent6", {"scheme": "accent6"}, '#F79646'],
  ["hlink", {"scheme": "hlink"}, '#0000FF'],
  ["folHlink", {"scheme": "folHlink"}, '#800080'],
  ["dk1", {"scheme": "dk1"}, '#000000'],
  ["lt1", {"scheme": "lt1"}, '#FFFFFF'],
  ["dk2", {"scheme": "dk2"}, '#1F497D'],
  ["lt2", {"scheme": "lt2"}, '#EEECE1'],
  ["dkBlue", {"prst": "dkBlue"}, '#00008B'],
  ["coral", {"prst": "coral"}, '#FF7F50'],
  ["ltGoldenrodYellow", {"prst": "ltGoldenrodYellow"}, '#FAFAD2'],
  ["medSeaGreen", {"prst": "medSeaGreen"}, '#3CB371'],
  ["dkSlateGray", {"prst": "dkSlateGray"}, '#2F4F4F'],
  ["sys-lastClr", {"sys": "windowText", "lastClr": "7F3F1F"}, '#7F3F1F'],
  ["hsl", {"hsl": {"h": 200, "s": 0.6, "l": 0.45}}, '#2E8AB8'],
  ["scrgb", {"scrgb": {"r": 0.8, "g": 0.2, "b": 0.05}}, '#E77C3F'],
  ["tint", {"srgb": "#3C8DBC", "mods": [["tint", 0.4]]}, '#CEDBE7'],
  ["shade", {"srgb": "#3C8DBC", "mods": [["shade", 0.6]]}, '#2E6F95'],
  ["comp", {"srgb": "#3C8DBC", "mods": [["comp"]]}, '#BC6B3C'],
  ["inv", {"srgb": "#3C8DBC", "mods": [["inv"]]}, '#FADEBB'],
  ["gray", {"srgb": "#3C8DBC", "mods": [["gray"]]}, '#7F7F7F'],
  ["alpha", {"srgb": "#3C8DBC", "mods": [["alpha", 0.5]]}, '#9DC5DD'],
  ["alphaOff", {"srgb": "#3C8DBC", "mods": [["alphaOff", -0.3]]}, '#76AECF'],
  ["alphaMod", {"srgb": "#3C8DBC", "mods": [["alphaMod", 0.5]]}, '#9DC5DD'],
  ["hue", {"srgb": "#3C8DBC", "mods": [["hue", 120]]}, '#3CBC3C'],
  ["hueOff", {"srgb": "#3C8DBC", "mods": [["hueOff", 90]]}, '#AB3CBC'],
  ["hueMod", {"srgb": "#3C8DBC", "mods": [["hueMod", 0.5]]}, '#65BC3C'],
  ["sat", {"srgb": "#3C8DBC", "mods": [["sat", 0.3]]}, '#5786A1'],
  ["satOff", {"srgb": "#3C8DBC", "mods": [["satOff", 0.2]]}, '#2394D5'],
  ["satMod", {"srgb": "#3C8DBC", "mods": [["satMod", 1.5]]}, '#1C95DC'],
  ["lum", {"srgb": "#3C8DBC", "mods": [["lum", 0.7]]}, '#8BBDDA'],
  ["lumOff", {"srgb": "#3C8DBC", "mods": [["lumOff", 0.2]]}, '#86BAD8'],
  ["lumMod", {"srgb": "#3C8DBC", "mods": [["lumMod", 0.6]]}, '#245571'],
  ["red", {"srgb": "#3C8DBC", "mods": [["red", 0.5]]}, '#BC8DBC'],
  ["redOff", {"srgb": "#3C8DBC", "mods": [["redOff", 0.2]]}, '#888DBC'],
  ["redMod", {"srgb": "#3C8DBC", "mods": [["redMod", 0.5]]}, '#298DBC'],
  ["green", {"srgb": "#3C8DBC", "mods": [["green", 0.5]]}, '#3CBCBC'],
  ["greenOff", {"srgb": "#3C8DBC", "mods": [["greenOff", 0.2]]}, '#3CB6BC'],
  ["greenMod", {"srgb": "#3C8DBC", "mods": [["greenMod", 0.5]]}, '#3C66BC'],
  ["blue", {"srgb": "#3C8DBC", "mods": [["blue", 0.2]]}, '#3C8D7C'],
  ["blueOff", {"srgb": "#3C8DBC", "mods": [["blueOff", -0.2]]}, '#3C8D96'],
  ["blueMod", {"srgb": "#3C8DBC", "mods": [["blueMod", 0.5]]}, '#3C8D89'],
  ["gamma", {"srgb": "#3C8DBC", "mods": [["gamma"]]}, '#85C4DF'],
  ["invGamma", {"srgb": "#3C8DBC", "mods": [["invGamma"]]}, '#0C4480'],
  ["accent1 lumMod60 lumOff40", {"scheme": "accent1", "mods": [["lumMod", 0.6], ["lumOff", 0.4]]}, '#95B3D7'],
  ["tx1 lumMod65 lumOff35", {"scheme": "tx1", "mods": [["lumMod", 0.65], ["lumOff", 0.35]]}, '#595959'],
  ["bg1 lumMod85", {"scheme": "bg1", "mods": [["lumMod", 0.85]]}, '#D9D9D9'],
  ["accent2 shade76", {"scheme": "accent2", "mods": [["shade", 0.76]]}, '#AA4643'],
  ["accent3 tint50 satMod300", {"scheme": "accent3", "mods": [["tint", 0.5], ["satMod", 3]]}, '#DAFDA7'],
  ["srgb red tint25", {"srgb": "FF0000", "mods": [["tint", 0.25]]}, '#FFE1E1'],
  ["srgb green shade25", {"srgb": "00B050", "mods": [["shade", 0.25]]}, '#005D27'],
  ["comp+lumMod", {"srgb": "#3C8DBC", "mods": [["comp"], ["lumMod", 0.5]]}, '#5E351E'],
  ["hueOff -60 satMod 0.5", {"srgb": "E04020", "mods": [["hueOff", -60], ["satMod", 0.5]]}, '#B050A0'],
]

const rgb = (h: string) => [1, 3, 5].map((i) => parseInt(h.slice(i, i + 2), 16))

describe('colour = PowerPoint', () => {
  for (const [name, spec, ppt] of CASES)
    test(name, () => {
      const r = resolveColorSpec(spec, { scheme: THEME })
      const painted = rgb(r.hex).map((v) => Math.round(v * r.alpha + 255 * (1 - r.alpha)))
      const want = rgb(ppt)
      painted.forEach((v, i) => expect(Math.abs(v - want[i])).toBeLessThanOrEqual(1))
    })
})

describe('colour model', () => {
  test('string shorthands: hex, scheme, preset', () => {
    expect(normalizeColor('#3c8dbc')).toEqual({ srgb: '3C8DBC' })
    expect(normalizeColor('tx1')).toEqual({ scheme: 'tx1' })
    expect(normalizeColor('dkBlue')).toEqual({ prst: 'dkBlue' })
  })
  test('the colour map swaps bg / tx (a dark slide)', () => {
    expect(resolveColorSpec('tx1', { clrMap: { tx1: 'lt1', bg1: 'dk1' } }).hex).toBe('#FFFFFF')
    expect(resolveColorSpec('bg1', { clrMap: { tx1: 'lt1', bg1: 'dk1' } }).hex).toBe('#000000')
  })
  test('phClr takes the style reference colour (with its own mods on top)', () => {
    expect(resolveColorSpec({ scheme: 'phClr', mods: [['lumMod', 0.75]] }, { phClr: 'accent1' }).hex).toBe('#2F5597')
  })
  test('the Office theme by default', () => {
    expect(resolveColorSpec({ scheme: 'accent1', mods: [['lumMod', 0.6], ['lumOff', 0.4]] }).hex).toBe('#8FAADC')
  })
  test('OOXML units out', () => {
    expect(toOoxmlColor({ scheme: 'accent1', mods: [['lumMod', 0.75], ['hueOff', 30], ['comp']] })).toEqual({
      el: 'schemeClr',
      attrs: { val: 'accent1' },
      mods: [{ name: 'lumMod', val: 75000 }, { name: 'hueOff', val: 1800000 }, { name: 'comp' }],
    })
    expect(toOoxmlColor({ hsl: { h: 200, s: 0.6, l: 0.45 } }).attrs).toEqual({ hue: 12000000, sat: 60000, lum: 45000 })
  })
})

describe('gradients = PowerPoint', () => {
  test('two stops at 0 / 100 %: linear RGB along a smoothstep (black → white 86 / 185 / 243 measured)', () => {
    const s = officeGradientStops([{ offset: 0, color: '#000000' }, { offset: 1, color: '#FFFFFF' }], 20)
    const at = (t: number) => parseInt(s.find((x) => Math.abs(x.offset - t) < 1e-9)!.color.slice(1, 3), 16)
    expect(Math.abs(at(0.2) - 86)).toBeLessThanOrEqual(5)
    expect(Math.abs(at(0.5) - 185)).toBeLessThanOrEqual(3)
    expect(Math.abs(at(0.8) - 243)).toBeLessThanOrEqual(2)
  })
  test('three stops, or stops off the ends: left to SVG (sRGB, as PowerPoint)', () => {
    const three = [{ offset: 0, color: '#FFC000' }, { offset: 0.5, color: '#00B050' }, { offset: 1, color: '#7030A0' }]
    expect(officeGradientStops(three)).toEqual(three)
    const inner = [{ offset: 0.25, color: '#000000' }, { offset: 0.75, color: '#FFFFFF' }]
    expect(officeGradientStops(inner)).toEqual(inner)
  })
})
