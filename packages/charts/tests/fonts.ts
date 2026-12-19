/**
 * fonts.ts — deterministic fonts for the parity harness.
 *
 * Unifont (bitmap-derived, fixed advance, no hinting) renders pixel-identically
 * across resvg / any renderer, so it is the default for parity cases. Set
 * `input.json.theme.fontFamily` to `"Unifont"` and the reference export (pptx)
 * to Unifont too — text then contributes ~nothing to the diff.
 */
import { readFileSync, existsSync } from 'node:fs'
import { resolve, dirname } from 'node:path'
import { fileURLToPath } from 'node:url'
import { fontMetricsProvider } from '@vyaz/core'

const HERE = dirname(fileURLToPath(import.meta.url))
export const UNIFONT_PATH = resolve(HERE, 'fixtures/unifont-17.0.05.otf')

const MAC_ARIAL = [
  '/System/Library/Fonts/Supplemental/Arial.ttf',
  '/System/Library/Fonts/Supplemental/Arial Bold.ttf',
  '/System/Library/Fonts/Supplemental/Arial Italic.ttf',
  '/System/Library/Fonts/Supplemental/Arial Bold Italic.ttf',
]

// Regular weight only — installed locally, not part of the parity corpus.
const ROBOTO = [`${process.env.HOME}/Library/Fonts/Roboto-Regular.ttf`]

/** TTF/OTF paths to feed resvg (`CHART_TEST_FONTS` overrides; Unifont first). */
export const FONT_FILES = (
  process.env.CHART_TEST_FONTS?.split(':') ?? [UNIFONT_PATH, ...MAC_ARIAL, ...ROBOTO]
).filter(existsSync)

export const FONTS_PINNED = FONT_FILES.length > 0

/**
 * Families whose files exist only on some machines (macOS system fonts, a
 * user-installed Roboto). A case whose `theme.fontFamily` is one of them can
 * only reproduce its goldens where the file is installed — elsewhere (CI)
 * text measures and rasterises differently. Unifont ships in `fixtures/`.
 */
const LOCAL_FAMILIES: Record<string, string[]> = { arial: MAC_ARIAL, roboto: ROBOTO }

/** False when `family` is a machine-local family whose font file is missing here. */
export function fontAvailable(family?: unknown): boolean {
  const files = typeof family === 'string' ? LOCAL_FAMILIES[family.toLowerCase()] : undefined
  return !files || existsSync(files[0])
}
export const DEFAULT_FONT_FAMILY = existsSync(UNIFONT_PATH) ? 'Unifont' : 'Arial'

let registered = false

/** Register the fonts vyaz's measurer needs (idempotent). */
export async function registerTestFonts(): Promise<void> {
  if (registered) return
  registered = true
  fontMetricsProvider.setMode('office')
  if (existsSync(UNIFONT_PATH)) {
    const data = readFileSync(UNIFONT_PATH)
    await fontMetricsProvider.registerFont('Unifont', { weight: 'normal', style: 'normal' }, data)
    await fontMetricsProvider.registerFont('Unifont', { weight: 'bold', style: 'normal' }, data)
    await fontMetricsProvider.registerFont('Unifont', { weight: 'normal', style: 'italic' }, data)
  }
  for (const p of MAC_ARIAL) {
    if (!existsSync(p)) continue
    const w = p.includes('Bold') ? 'bold' : 'normal'
    const st = p.includes('Italic') ? 'italic' : 'normal'
    try {
      await fontMetricsProvider.registerFont('Arial', { weight: w, style: st }, readFileSync(p))
    } catch {
      /* ignore */
    }
  }
  for (const p of ROBOTO) {
    if (!existsSync(p)) continue
    try {
      const data = readFileSync(p)
      // regular weight only — resvg falls back to it for bold/italic requests
      await fontMetricsProvider.registerFont('Roboto', { weight: 'normal', style: 'normal' }, data)
      await fontMetricsProvider.registerFont('Roboto', { weight: 'bold', style: 'normal' }, data)
    } catch {
      /* ignore */
    }
  }
  await fontMetricsProvider.waitForPendingRegistrations()
}
