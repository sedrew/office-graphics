/**
 * fills.test.ts — `EG_FillProperties` beyond solid / linear / pattern:
 * path gradients, linear options, picture fills + blip effects, group fill —
 * SVG output and the DrawingML description.
 */
import { describe, test, expect } from 'vitest'
import { renderShapeSVG, toDrawingML, blipFilter, type ShapeSpec, type BlipEffect } from '../src/index.js'

const WB = [{ offset: 0, color: '#FFFFFF' }, { offset: 1, color: '#1F4E79' }]
const PIC = 'data:image/png;base64,iVBORw0KGgo='
const base = (fill: ShapeSpec['fill'], extra: Partial<ShapeSpec> = {}): ShapeSpec => ({ preset: 'rect', w: 200, h: 140, fill, stroke: null, ...extra })

describe('path gradients', () => {
  test('circle → a user-space radial gradient (outer circle centred, radius = half-diagonal)', () => {
    const { svg } = renderShapeSVG(base({ type: 'pathGradient', path: 'circle', stops: WB, focus: { l: 0, t: 0, r: 1, b: 1 } }))
    expect(svg).toMatch(/<radialGradient id="s-grad" gradientUnits="userSpaceOnUse" cx="100" cy="70" r="122.066" fx="0" fy="0">/)
    // two stops at 0 / 100 %: sampled (sRGB, t^1.87)
    expect((svg.match(/<stop /g) ?? []).length).toBe(25)
  })

  test('rect → a flat focus + trapezoids under the outline, clipped to it', () => {
    const { svg } = renderShapeSVG(base({ type: 'pathGradient', path: 'rect', stops: WB }))
    expect(svg).toContain('<clipPath id="s-clip">')
    expect(svg).toMatch(/<g clip-path="url\(#s-clip\)"><rect x="100" y="70" width="0" height="0" fill="#FFFFFF"\/>(<polygon [^>]+\/>){4}<\/g><path [^>]*fill="none"/)
  })

  test('shape → concentric copies of the outline', () => {
    const { svg } = renderShapeSVG(base({ type: 'pathGradient', path: 'shape', stops: WB }, { preset: 'star5' }))
    expect((svg.match(/scale\(/g) ?? []).length).toBe(64)
  })

  test('a 3-stop list is not resampled', () => {
    const { svg } = renderShapeSVG(base({ type: 'pathGradient', path: 'circle', stops: [WB[0], { offset: 0.5, color: '#FFFF00' }, WB[1]] }))
    expect((svg.match(/<stop /g) ?? []).length).toBe(3)
  })
})

describe('linear options', () => {
  const lin = (o: object) => base({ type: 'linearGradient', angle: 45, stops: WB, ...o })

  test('scaled (default) off the axes: unit square + the box matrix', () => {
    expect(renderShapeSVG(lin({})).svg).toMatch(/x1="0" y1="0" x2="1" y2="1" gradientTransform="matrix\(200 0 0 140 0 0\)"/)
  })

  test('angles on the axes keep the bounding-box gradient', () => {
    expect(renderShapeSVG(lin({ angle: 90 })).svg).toContain('gradientUnits="objectBoundingBox"')
  })

  test('scaled: false → the true angle in user space', () => {
    const { svg } = renderShapeSVG(lin({ scaled: false }))
    expect(svg).toMatch(/<linearGradient id="s-grad" gradientUnits="userSpaceOnUse" x1="15" y1="-15" x2="185" y2="155">/)
  })

  test('tileRect → spans the tile, reflected past it', () => {
    const { svg } = renderShapeSVG(lin({ angle: 0, tile: { l: 0, t: 0, r: 0.5, b: 0 } }))
    expect(svg).toContain('spreadMethod="reflect"')
    expect(svg).toContain('matrix(100 0 0 140 0 0)')
  })

  test('rotWithShape: false undoes the shape rotation', () => {
    const { svg } = renderShapeSVG(lin({ angle: 0, rotWithShape: false }), {})
    expect(svg).not.toContain('rotate(-')
    const turned = renderShapeSVG({ ...lin({ angle: 0, rotWithShape: false }), rotation: 30 }).svg
    expect(turned).toContain('gradientTransform="rotate(-30 100 70) matrix(200 0 0 140 0 0)"')
  })
})

describe('picture fills', () => {
  test('stretch: the picture fills the box inset by fillRect', () => {
    const { svg } = renderShapeSVG(base({ type: 'picture', src: PIC, stretch: { l: 0.1, t: 0.2, r: 0.3, b: 0 } }))
    expect(svg).toContain(`<image href="${PIC}" x="20" y="28" width="120" height="112" preserveAspectRatio="none"/>`)
    expect(svg).toContain('clip-path="url(#s-clip)"')
  })

  test('srcRect: the cropped part covers the box, the rest is clipped', () => {
    const { svg } = renderShapeSVG(base({ type: 'picture', src: PIC, crop: { l: 0.25, t: 0, r: 0.25, b: 0.5 } }))
    expect(svg).toContain('x="-100" y="0" width="400" height="280"')
    expect(svg).toContain('<clipPath id="s-pic-crop">')
  })

  test('tile: a pattern of the scaled picture, flipped cells mirrored', () => {
    const { svg } = renderShapeSVG(base({ type: 'picture', src: PIC, size: { w: 80, h: 60 }, tile: { sx: 0.5, sy: 0.5, flip: 'xy', algn: 'ctr' } }))
    expect(svg).toMatch(/<pattern id="s-pic" patternUnits="userSpaceOnUse" x="80" y="55" width="80" height="60">/)
    expect((svg.match(/<image /g) ?? []).length).toBe(4)
    expect(svg).toContain('scale(-1 -1)')
  })

  test('effects → one filter on the picture', () => {
    const { svg } = renderShapeSVG(base({ type: 'picture', src: PIC, effects: [{ type: 'grayscl' }, { type: 'alphaModFix', amt: 0.4 }] }))
    expect(svg).toContain('<filter id="s-pic-fx"')
    expect(svg).toContain('filter="url(#s-pic-fx)"')
  })
})

describe('blip effects', () => {
  const f = (e: BlipEffect) => blipFilter([e], 'f')
  test('each effect emits primitives', () => {
    const all: BlipEffect[] = [
      { type: 'alphaBiLevel', thresh: 0.5 }, { type: 'alphaCeiling' }, { type: 'alphaFloor' }, { type: 'alphaInv', color: '#7030A0' },
      { type: 'alphaMod', effects: [{ type: 'alphaModFix', amt: 0.5 }] }, { type: 'alphaModFix', amt: 0.4 }, { type: 'alphaRepl', a: 0.5 },
      { type: 'biLevel', thresh: 0.5 }, { type: 'blur', rad: 6 }, { type: 'clrChange', from: '#DC2828', to: '#7030A0' },
      { type: 'clrRepl', color: '#7030A0' }, { type: 'duotone', colors: ['#000080', '#FFFF00'] },
      { type: 'fillOverlay', blend: 'mult', color: '#00B0F0' }, { type: 'grayscl' }, { type: 'hsl', hue: 90, sat: 1, lum: 1 },
      { type: 'lum', bright: 0.2, contrast: 0.4 }, { type: 'tint', hue: 200, amt: 0.5 },
    ]
    for (const e of all) expect(f(e), e.type).toMatch(/^<filter id="f" .*<\/filter>$/)
  })

  test('grayscl / biLevel / duotone use BT.709 weights', () => {
    expect(f({ type: 'grayscl' })).toContain('0.2126 0.7152 0.0722 0 0')
  })

  test('lum is the measured linear map', () => {
    expect(f({ type: 'lum', bright: 0, contrast: -0.3 })).toContain('slope="0.7" intercept="0.15"')
  })

  test('hsl at its unchanged setting draws nothing; the schema default (0) draws black', () => {
    expect(f({ type: 'hsl', sat: 1, lum: 1 })).toBe('')
    expect(f({ type: 'hsl' })).toContain('values="0 0 0 0 0 0 0 0 0 0 0 0 0 0 0 0 0 0 1 0"')
  })

  test('effect colours resolve against the theme', () => {
    const { svg } = renderShapeSVG({ ...base({ type: 'picture', src: PIC, effects: [{ type: 'clrRepl', color: 'accent2' }] }), theme: { scheme: { accent2: '#ED7D31' } } as any })
    expect(svg).toContain('flood-color="#ED7D31"')
  })
})

describe('group fill', () => {
  test('draws the group fill over the group box', () => {
    const { svg } = renderShapeSVG(base({ type: 'group' }), {
      groupFill: { fill: { type: 'linearGradient', angle: 0, stops: WB }, box: { x: -100, y: 0, w: 400, h: 140 } },
    })
    expect(svg).toContain('id="s-grp-grad" gradientUnits="userSpaceOnUse"')
    expect(svg).toContain('matrix(400 0 0 140 -100 0)')
  })

  test('no group fill → no fill', () => {
    expect(renderShapeSVG(base({ type: 'group' })).svg).toContain('fill="none"')
  })
})

describe('DrawingML', () => {
  test('path gradient → gradFill + path + fillToRect', () => {
    const d = toDrawingML(base({ type: 'pathGradient', path: 'rect', stops: WB, focus: { l: 0.5, t: 0.5, r: 0.5, b: 0.5 } }))
    expect(d.fill).toMatchObject({ type: 'gradient', path: 'rect', focus: { l: 0.5, t: 0.5, r: 0.5, b: 0.5 } })
  })

  test('linear options', () => {
    const d = toDrawingML(base({ type: 'linearGradient', angle: 45, stops: WB, scaled: false, tile: { l: 0, t: 0, r: 0.5, b: 0 }, rotWithShape: false }))
    expect(d.fill).toMatchObject({ type: 'gradient', angle: 45, scaled: false, tile: { r: 0.5 }, rotWithShape: false })
  })

  test('picture → blipFill', () => {
    const d = toDrawingML(base({ type: 'picture', src: PIC, crop: { l: 0.25, t: 0, r: 0.25, b: 0 }, tile: { sx: 0.5 }, effects: [{ type: 'grayscl' }] }))
    expect(d.fill).toEqual({ type: 'picture', src: PIC, effects: [{ type: 'grayscl' }], crop: { l: 0.25, t: 0, r: 0.25, b: 0 }, tile: { sx: 0.5 } })
  })

  test('group → grpFill', () => {
    expect(toDrawingML(base({ type: 'group' })).fill).toEqual({ type: 'group' })
  })
})
