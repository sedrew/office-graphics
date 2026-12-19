/**
 * surface/path.ts — `PathCmd[]` → SVG `d` string.
 *
 * The implementation now lives in `core/path/to-d.ts` so the chart and shape
 * renderers emit byte-identical path data. This module keeps the historical
 * names (`pathToD`, `num`) that the rest of `charts` imports.
 */
import { toD, num } from '@office-graphics/core/path/to-d.js'

export { num }

export const pathToD = (cmds: Parameters<typeof toD>[0]): string => toD(cmds)
