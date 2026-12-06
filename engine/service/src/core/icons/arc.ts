// An SVG elliptical arc as cubic Beziers, by SVG 2's implementation notes (B.2.4 and B.2.5): the endpoint form turned
// to centre form, radii too small for the chord scaled up, then pieces of at most 90 degrees, each one Bezier whose
// handles are 4/3 tan(piece / 4) of the tangent.

/** One cubic: its two handles and its end point. */
export type Cubic = readonly [number, number, number, number, number, number];

export interface Arc {
  readonly rx: number;
  readonly ry: number;
  /** The x-axis rotation in degrees. */
  readonly rotation: number;
  readonly large: boolean;
  readonly sweep: boolean;
}

const QUARTER = Math.PI / 2;

/** The arc from (x1, y1) to (x2, y2) as cubics; none when the ends are one point, and null when a radius is 0 (a line). */
export function arcToCubics(
  x1: number,
  y1: number,
  arc: Arc,
  x2: number,
  y2: number,
): readonly Cubic[] | null {
  if (x1 === x2 && y1 === y2) return [];
  let rx = Math.abs(arc.rx);
  let ry = Math.abs(arc.ry);
  if (rx === 0 || ry === 0) return null;
  const phi = (arc.rotation * Math.PI) / 180;
  const cos = Math.cos(phi);
  const sin = Math.sin(phi);
  const dx = (x1 - x2) / 2;
  const dy = (y1 - y2) / 2;
  const x1p = cos * dx + sin * dy;
  const y1p = -sin * dx + cos * dy;
  const lambda = (x1p * x1p) / (rx * rx) + (y1p * y1p) / (ry * ry);
  if (lambda > 1) {
    rx *= Math.sqrt(lambda);
    ry *= Math.sqrt(lambda);
  }
  const num = rx * rx * ry * ry - rx * rx * y1p * y1p - ry * ry * x1p * x1p;
  const den = rx * rx * y1p * y1p + ry * ry * x1p * x1p;
  const co = (arc.large === arc.sweep ? -1 : 1) * Math.sqrt(Math.max(0, num / den));
  const cxp = (co * rx * y1p) / ry;
  const cyp = (-co * ry * x1p) / rx;
  const cx = cos * cxp - sin * cyp + (x1 + x2) / 2;
  const cy = sin * cxp + cos * cyp + (y1 + y2) / 2;
  const ux = (x1p - cxp) / rx;
  const uy = (y1p - cyp) / ry;
  const vx = (-x1p - cxp) / rx;
  const vy = (-y1p - cyp) / ry;
  const start = Math.atan2(uy, ux);
  let turn = Math.atan2(ux * vy - uy * vx, ux * vx + uy * vy);
  if (!arc.sweep && turn > 0) turn -= 2 * Math.PI;
  if (arc.sweep && turn < 0) turn += 2 * Math.PI;
  // The tolerance keeps a quarter turn that rounding made a hair larger one piece, not two.
  const pieces = Math.max(1, Math.ceil(Math.abs(turn) / QUARTER - 1e-9));
  const step = turn / pieces;
  const k = (4 / 3) * Math.tan(step / 4);
  const at = (t: number): readonly [number, number] => {
    const ex = rx * Math.cos(t);
    const ey = ry * Math.sin(t);
    return [cx + cos * ex - sin * ey, cy + sin * ex + cos * ey];
  };
  const tangent = (t: number): readonly [number, number] => {
    const ex = -rx * Math.sin(t);
    const ey = ry * Math.cos(t);
    return [cos * ex - sin * ey, sin * ex + cos * ey];
  };
  const out: Cubic[] = [];
  for (let i = 0; i < pieces; i++) {
    const t0 = start + i * step;
    const t1 = t0 + step;
    const [px, py] = i === 0 ? [x1, y1] : at(t0);
    const [qx, qy] = i === pieces - 1 ? [x2, y2] : at(t1);
    const [ax, ay] = tangent(t0);
    const [bx, by] = tangent(t1);
    out.push([px + k * ax, py + k * ay, qx - k * bx, qy - k * by, qx, qy]);
  }
  return out;
}
