/**
 * render/svg.ts — `Shape` IR → SVG path string.
 *
 * Thin: lower the IR to `PathCmd[]` (`core`) then serialise. `import` this and
 * you don't pull the CSS encoder.
 */
import { toD } from '@office-graphics/core/path/to-d.js'
import { shapeToPath } from '@office-graphics/core/shape/render/path.js'
import type { Shape } from '@office-graphics/core/shape/ir.js'

/** The `d` attribute string. */
export const shapeToD = (s: Shape, precision = 3): string => toD(shapeToPath(s), precision)

/** A complete `<path …/>` element. `attrs` is a pre-formatted attribute string. */
export const shapeToSvgPath = (s: Shape, attrs = 'fill="#000"'): string => `<path d="${shapeToD(s)}" ${attrs}/>`
