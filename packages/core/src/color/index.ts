/** color/ — DrawingML colour model (`EG_ColorChoice`, `EG_ColorTransform`), resolved to sRGB. */
export {
  resolveColorSpec,
  applyColorMods,
  normalizeColor,
  isSchemeName,
  toOoxmlColor,
  toOoxmlMods,
  rgbToHsl,
  hslToRgb,
  OFFICE_SCHEME,
  DEFAULT_CLR_MAP,
  officeGradientStops,
  pathGradientStops,
} from './color.js'
export type { ColorSpec, ColorMod, ColorModName, ColorContext, ResolvedColor, SchemeColorName, ThemeColorName, GradientStopHex } from './color.js'
export { PRESET_COLORS, SYSTEM_COLORS } from './tables.js'
export type { PresetColorName, SystemColorName } from './tables.js'
