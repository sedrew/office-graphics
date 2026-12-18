/**
 * format.ts — number-format enum → formatter. Pure.
 *
 * Presets (see `NumFmt` in spec.ts) and Excel format codes (`numfmt.ts`).
 * Grouping uses a fixed `,` / `.` (en-US) locale.
 */
import type { NumFmt } from './spec.js'
import { compileFormat } from './numfmt.js'

const GROUP = ','
const DECIMAL = '.'

function group(intStr: string): string {
  const neg = intStr.startsWith('-')
  const digits = neg ? intStr.slice(1) : intStr
  let out = ''
  for (let i = 0; i < digits.length; i++) {
    if (i > 0 && (digits.length - i) % 3 === 0) out += GROUP
    out += digits[i]
  }
  return (neg ? '-' : '') + out
}

function fixed(v: number, dp: number, grouped: boolean): string {
  const s = v.toFixed(dp)
  if (!grouped) return dp > 0 ? s.replace('.', DECIMAL) : s
  const [int, frac] = s.split('.')
  return group(int) + (frac ? DECIMAL + frac : '')
}

/** "General": shortest round-trip, no grouping. */
function general(v: number): string {
  if (!Number.isFinite(v)) return ''
  if (Object.is(v, -0)) return '0'
  const s = String(Number(v.toPrecision(12)))
  return s.includes('.') ? s.replace('.', DECIMAL) : s
}

/** Excel rounding: half away from zero. */
function roundExcel(v: number): number {
  return Math.sign(v) * Math.round(Math.abs(v))
}

export function makeFormatter(fmt: NumFmt = 'general'): (v: number) => string {
  if (typeof fmt === 'function') return fmt
  if (typeof fmt === 'object') {
    const f = compileFormat(fmt.formatCode)
    return (v) => f(v).text
  }
  switch (fmt) {
    case 'int':
      return (v) => group(Math.round(v).toString())
    case 'float1':
      return (v) => fixed(v, 1, true)
    case 'float2':
      return (v) => fixed(v, 2, true)
    case 'percent':
      // Excel `0%`: whole percent. `toPrecision(12)` first so 0.29·100 =
      // 28.999… rounds as 29.
      return (v) => roundExcel(Number((v * 100).toPrecision(12))) + '%'
    case 'thousands':
      return (v) => group(Math.round(v).toString())
    case 'currency':
      return (v) => '$' + fixed(v, 2, true)
    case 'general':
    default:
      return general
  }
}

/** The colour a format code gives a value (`[Red]` …), if any. */
export function makeFormatColor(fmt: NumFmt | undefined): ((v: number) => string | undefined) | undefined {
  if (!fmt || typeof fmt !== 'object') return undefined
  const f = compileFormat(fmt.formatCode)
  return /\[(black|blue|cyan|green|magenta|red|white|yellow)\]/i.test(fmt.formatCode) ? (v) => f(v).color : undefined
}
