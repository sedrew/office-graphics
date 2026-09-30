/**
 * math/units.ts — unit conversions. Pure, no state.
 *
 * `charts` works in pt. `shapes` takes PowerPoint-native input: lengths in EMU
 * (English Metric Units) and angles in 60000ths of a degree. Everything inside
 * `core` past the entry boundary is pt + radians.
 */

/** EMU per inch (OOXML). */
export const EMU_PER_INCH = 914400
/** EMU per point (72 pt / inch). */
export const EMU_PER_PT = 12700
/** CSS px per pt (96 dpi). */
export const PX_PER_PT = 96 / 72
/** pt per CSS px. */
export const PT_PER_PX = 72 / 96
/** DrawingML angle unit: 60000 per degree. */
export const DEG60K_PER_DEG = 60000

export const emuToPt = (emu: number): number => emu / EMU_PER_PT
export const ptToEmu = (pt: number): number => pt * EMU_PER_PT
export const emuToPx = (emu: number): number => (emu / EMU_PER_PT) * PX_PER_PT

export const ptToPx = (pt: number): number => pt * PX_PER_PT
export const pxToPt = (px: number): number => px * PT_PER_PX

export const degToRad = (deg: number): number => (deg * Math.PI) / 180
export const radToDeg = (rad: number): number => (rad * 180) / Math.PI

/** DrawingML 60000ths-of-a-degree → radians. */
export const deg60kToRad = (a: number): number => (a / DEG60K_PER_DEG) * (Math.PI / 180)
/** radians → DrawingML 60000ths of a degree. */
export const radToDeg60k = (a: number): number => (a * 180) / Math.PI * DEG60K_PER_DEG
