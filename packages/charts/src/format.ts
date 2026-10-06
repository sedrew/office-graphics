/**
 * format.ts — number-format enum → formatter. Pure.
 *
 * v1 is a small closed enum (see `NumFmt` in spec.ts). Full Excel format-code
 * parsing (`#,##0.00;[Red]-0.0`, date codes) is a later milestone. Grouping
 * uses a fixed `,` / `.` locale for now.
 */
import type { NumFmt } from './spec.js'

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
