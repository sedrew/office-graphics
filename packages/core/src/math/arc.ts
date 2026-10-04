/**
 * math/arc.ts — elliptical-arc conversions. Pure.
 *
 * SVG's `A` command is endpoint-parametrised (rx ry rot large sweep x y);
 * DrawingML `arcTo` and most geometry math are centre-parametrised (centre,
 * radii, start angle, sweep angle). This module converts both ways.
 *
 * Refs: SVG 1.1 Appendix F.6 (implementation notes for the elliptical arc).
 * Angles here are radians. `sweep` follows SVG: 1 = the arc is drawn in the
 * direction of increasing angle (clockwise in a y-down frame).
 */
import type { Pt, PathCmd } from '../geometry/types.js'
import { deg60kToRad } from './units.js'

export interface CenterArc {
  cx: number
  cy: number
  rx: number
  ry: number
  /** x-axis rotation, radians. */
  phi: number
  /** start angle (parametric), radians. */
  startAngle: number
  /** signed sweep, radians. */
  deltaAngle: number
}

export interface EndpointArc {
  x1: number
  y1: number
  x2: number
  y2: number
  rx: number
  ry: number
  /** x-axis rotation, radians. */
  phi: number
  largeArc: 0 | 1
  sweep: 0 | 1
}

/** Point on a (possibly rotated) ellipse at parametric angle `t`. */
export function ellipsePoint(a: CenterArc, t: number): Pt {
  const cos = Math.cos(a.phi)
  const sin = Math.sin(a.phi)
  const x = a.rx * Math.cos(t)
  const y = a.ry * Math.sin(t)
  return { x: a.cx + x * cos - y * sin, y: a.cy + x * sin + y * cos }
}

/** Centre parametrisation → endpoint parametrisation (SVG `A` inputs). */
export function centerToEndpoint(a: CenterArc): EndpointArc {
  const p1 = ellipsePoint(a, a.startAngle)
  const p2 = ellipsePoint(a, a.startAngle + a.deltaAngle)
  return {
    x1: p1.x,
    y1: p1.y,
    x2: p2.x,
    y2: p2.y,
    rx: Math.abs(a.rx),
    ry: Math.abs(a.ry),
    phi: a.phi,
    largeArc: Math.abs(a.deltaAngle) > Math.PI ? 1 : 0,
    sweep: a.deltaAngle > 0 ? 1 : 0,
  }
}

const clampAcos = (v: number) => Math.acos(Math.min(1, Math.max(-1, v)))

/** Endpoint parametrisation (SVG `A`) → centre parametrisation. F.6.5 / F.6.6. */
export function endpointToCenter(e: EndpointArc): CenterArc {
  const { x1, y1, x2, y2, largeArc, sweep } = e
  const phi = e.phi
  let rx = Math.abs(e.rx)
  let ry = Math.abs(e.ry)
  if (rx === 0 || ry === 0) {
    // Degenerate — treat as a straight line's midpoint circle.
    return { cx: (x1 + x2) / 2, cy: (y1 + y2) / 2, rx, ry, phi, startAngle: 0, deltaAngle: 0 }
  }
  const cosP = Math.cos(phi)
  const sinP = Math.sin(phi)
  const dx = (x1 - x2) / 2
  const dy = (y1 - y2) / 2
  const x1p = cosP * dx + sinP * dy
  const y1p = -sinP * dx + cosP * dy

  // F.6.6.2 — scale radii up if they can't span the endpoints.
  const lambda = (x1p * x1p) / (rx * rx) + (y1p * y1p) / (ry * ry)
  if (lambda > 1) {
    const s = Math.sqrt(lambda)
    rx *= s
    ry *= s
  }

  const num = rx * rx * ry * ry - rx * rx * y1p * y1p - ry * ry * x1p * x1p
  const den = rx * rx * y1p * y1p + ry * ry * x1p * x1p
  let co = den === 0 ? 0 : Math.sqrt(Math.max(0, num / den))
  if (largeArc === sweep) co = -co
  const cxp = (co * (rx * y1p)) / ry
  const cyp = (co * -(ry * x1p)) / rx

  const cx = cosP * cxp - sinP * cyp + (x1 + x2) / 2
  const cy = sinP * cxp + cosP * cyp + (y1 + y2) / 2

  const ang = (ux: number, uy: number, vx: number, vy: number) => {
    const sign = ux * vy - uy * vx < 0 ? -1 : 1
    const d = Math.hypot(ux, uy) * Math.hypot(vx, vy)
    return sign * clampAcos(d === 0 ? 1 : (ux * vx + uy * vy) / d)
  }
  const startAngle = ang(1, 0, (x1p - cxp) / rx, (y1p - cyp) / ry)
  let deltaAngle = ang(
    (x1p - cxp) / rx,
    (y1p - cyp) / ry,
    (-x1p - cxp) / rx,
    (-y1p - cyp) / ry,
  )
  if (sweep === 0 && deltaAngle > 0) deltaAngle -= 2 * Math.PI
  if (sweep === 1 && deltaAngle < 0) deltaAngle += 2 * Math.PI

  return { cx, cy, rx, ry, phi, startAngle, deltaAngle }
}

/**
 * DrawingML `arcTo(wR, hR, stAng, swAng)` → one SVG `A` command.
 *
 * The pen is at `from`. DrawingML angles are 60000ths of a degree, measured
 * from +x, clockwise (y-down). They are *visual* angles — the direction of the
 * ray from the centre — so on a non-circular ellipse they are first mapped to
 * the ellipse parameter `t = atan2(wR·sin a, hR·cos a)`. The arc's centre is
 * derived from the current point:  C = from − (wR·cos t0, hR·sin t0).
 */
export function drawmlArcTo(
  from: Pt,
  wR: number,
  hR: number,
  stAng60k: number,
  swAng60k: number,
): PathCmd {
  // visual angle → ellipse parameter, kept on the same turn as the input
  const param = (a: number) => {
    const t = Math.atan2(wR * Math.sin(a), hR * Math.cos(a))
    return t + 2 * Math.PI * Math.round((a - t) / (2 * Math.PI))
  }
  const st0 = deg60kToRad(stAng60k)
  const st = param(st0)
  const sw = param(st0 + deg60kToRad(swAng60k)) - st
  const cx = from.x - wR * Math.cos(st)
  const cy = from.y - hR * Math.sin(st)
  const end = ellipsePoint(
    { cx, cy, rx: wR, ry: hR, phi: 0, startAngle: st, deltaAngle: sw },
    st + sw,
  )
  const largeArc: 0 | 1 = Math.abs(sw) > Math.PI ? 1 : 0
  const sweep: 0 | 1 = sw >= 0 ? 1 : 0
  return ['A', Math.abs(wR), Math.abs(hR), 0, largeArc, sweep, end.x, end.y]
}
