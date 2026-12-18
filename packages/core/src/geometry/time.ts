/**
 * geometry/time.ts — date (time-scale) category axes. Pure.
 *
 * A `c:dateAx` lays its categories out in time: one slot per base unit (day /
 * month / year) from the earliest to the latest date, so missing dates leave
 * empty slots. Dates are Excel serials (1899-12-30 epoch); ISO `YYYY-MM-DD`
 * strings are accepted too.
 */

export type TimeUnit = 'days' | 'months' | 'years'

const EPOCH = Date.UTC(1899, 11, 30)
const DAY = 86400000

/** Excel serial of a category (`number` as is, `YYYY-MM-DD…` parsed), else null. */
export function toSerial(c: string | number): number | null {
  if (typeof c === 'number') return Number.isFinite(c) ? c : null
  const m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(c.trim())
  if (!m) return null
  return (Date.UTC(+m[1], +m[2] - 1, +m[3]) - EPOCH) / DAY
}

function ymd(serial: number): [number, number, number] {
  const d = new Date(EPOCH + Math.floor(serial) * DAY)
  return [d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate()]
}

/** Index of the unit period a serial falls in (days since epoch, months since year 0, years). */
export function periodOf(serial: number, unit: TimeUnit): number {
  if (unit === 'days') return Math.floor(serial)
  const [y, m] = ymd(serial)
  return unit === 'months' ? y * 12 + m : y
}

/** First day (serial) of a unit period. */
export function periodStart(period: number, unit: TimeUnit): number {
  if (unit === 'days') return period
  const t = unit === 'months' ? Date.UTC(Math.floor(period / 12), period % 12, 1) : Date.UTC(period, 0, 1)
  return (t - EPOCH) / DAY
}

/**
 * Excel's automatic base unit: years when every date shares its month and day,
 * months when every date shares its day of the month, else days.
 */
export function autoBaseUnit(serials: number[]): TimeUnit {
  if (serials.length < 2) return 'days'
  const d = serials.map(ymd)
  const sameDay = d.every((x) => x[2] === d[0][2])
  if (sameDay && d.every((x) => x[1] === d[0][1])) return 'years'
  return sameDay ? 'months' : 'days'
}

export interface TimeSlots {
  base: TimeUnit
  /** First day (serial) of every slot, earliest first. */
  slots: number[]
  /** Slot of each input date. */
  slotOf: number[]
  /** Slots that hold at least one input date. */
  filled: boolean[]
  /** Slots that start a major interval (`majorUnit` × `majorTimeUnit`, counted from the first slot). */
  major: number[]
}

export function timeSlots(
  serials: number[],
  opts: { base?: TimeUnit; majorUnit?: number; majorTimeUnit?: TimeUnit } = {},
): TimeSlots {
  const base = opts.base ?? autoBaseUnit(serials)
  const per = serials.map((s) => periodOf(s, base))
  const lo = Math.min(...per)
  const hi = Math.max(...per)
  const n = per.length ? Math.min(hi - lo + 1, 100000) : 0
  const slots = Array.from({ length: n }, (_, k) => periodStart(lo + k, base))
  const slotOf = per.map((p) => p - lo)
  const filled = new Array<boolean>(n).fill(false)
  for (const k of slotOf) filled[k] = true
  // a major interval starts where the major-unit period changes, every `majorUnit` periods
  const mu = opts.majorTimeUnit ?? base
  const step = Math.max(1, Math.round(opts.majorUnit ?? 1))
  const major: number[] = []
  const first = n ? periodOf(slots[0], mu) : 0
  let prev = NaN
  slots.forEach((s, k) => {
    const p = periodOf(s, mu)
    if (p !== prev && (p - first) % step === 0) major.push(k)
    prev = p
  })
  return { base, slots, slotOf, filled, major }
}
