// SVG path data (SVG 2, section 9.3) as absolute moves, lines, cubics and closes: every command, absolute and
// relative, with its implicit repeats; numbers that run together ("1.5.5" is 1.5 and .5, "1-1" is 1 and -1); arc
// flags glued to what follows ("a1 1 0 011 1"); S and T reflecting the handle before them; quadratics raised to
// cubics; arcs as cubics of at most 90 degrees.
import { arcToCubics } from "./arc.ts";

export type Segment =
  | readonly ["M" | "L", number, number]
  | readonly ["C", number, number, number, number, number, number]
  | readonly ["Z"];

interface Cursor {
  /** Whether only separators are left. */
  end(): boolean;
  /** The command letter here, taken, or null when a number is here. */
  command(): string | null;
  number(): number;
  flag(): boolean;
  error(what: string): Error;
}

const NUMBER = /[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?/y;
const SEPARATORS = /[\s,]*/y;
const COMMANDS = "MmLlHhVvCcSsQqTtAaZz";

function cursor(d: string): Cursor {
  let at = 0;
  const skip = (): void => {
    SEPARATORS.lastIndex = at;
    SEPARATORS.test(d);
    at = SEPARATORS.lastIndex;
  };
  const error = (what: string): Error => new Error(`path data "${d}": ${what} at ${at}`);
  return {
    end: () => {
      skip();
      return at >= d.length;
    },
    command: () => {
      skip();
      const c = d.charAt(at);
      if (c === "" || !COMMANDS.includes(c)) return null;
      at++;
      return c;
    },
    number: () => {
      skip();
      NUMBER.lastIndex = at;
      const m = NUMBER.exec(d);
      if (m === null) throw error("a number is wanted");
      at = NUMBER.lastIndex;
      return Number(m[0]);
    },
    flag: () => {
      skip();
      const c = d.charAt(at);
      if (c !== "0" && c !== "1") throw error("an arc flag, 0 or 1, is wanted");
      at++;
      return c === "1";
    },
    error,
  };
}

interface State {
  x: number;
  y: number;
  /** The start of the subpath, where a close returns. */
  sx: number;
  sy: number;
  /** Whether the subpath has its move: a command after a close starts a new one at the same start. */
  open: boolean;
  /** The handle a following S (after C or S) or T (after Q or T) reflects. */
  last: { readonly kind: "C" | "Q"; readonly x: number; readonly y: number } | null;
  readonly out: Segment[];
}

function begin(s: State): void {
  if (s.open) return;
  s.out.push(["M", s.sx, s.sy]);
  s.open = true;
}

function lineTo(s: State, x: number, y: number): void {
  begin(s);
  s.out.push(["L", x, y]);
  s.x = x;
  s.y = y;
  s.last = null;
}

function cubicTo(s: State, c: readonly [number, number, number, number, number, number]): void {
  begin(s);
  s.out.push(["C", ...c]);
  s.x = c[4];
  s.y = c[5];
  s.last = { kind: "C", x: c[2], y: c[3] };
}

/** A quadratic is the cubic whose handles lie 2/3 of the way from each end to its control point. */
function quadTo(s: State, qx: number, qy: number, x: number, y: number): void {
  const t = 2 / 3;
  cubicTo(s, [
    s.x + t * (qx - s.x),
    s.y + t * (qy - s.y),
    x + t * (qx - x),
    y + t * (qy - y),
    x,
    y,
  ]);
  s.last = { kind: "Q", x: qx, y: qy };
}

/** The handle reflected through the current point when the command before was of `kind`, else the current point. */
function reflected(s: State, kind: "C" | "Q"): readonly [number, number] {
  return s.last?.kind === kind ? [2 * s.x - s.last.x, 2 * s.y - s.last.y] : [s.x, s.y];
}

function arcTo(s: State, c: Cursor, ox: number, oy: number): void {
  const arc = {
    rx: c.number(),
    ry: c.number(),
    rotation: c.number(),
    large: c.flag(),
    sweep: c.flag(),
  };
  const x = ox + c.number();
  const y = oy + c.number();
  const cubics = arcToCubics(s.x, s.y, arc, x, y);
  if (cubics === null) return lineTo(s, x, y);
  for (const cubic of cubics) cubicTo(s, cubic);
  s.last = null;
}

/** One argument set of a command; `rel` for its lower-case form. */
function step(s: State, c: Cursor, command: string, rel: boolean): void {
  const ox = rel ? s.x : 0;
  const oy = rel ? s.y : 0;
  const p = (): readonly [number, number] => [ox + c.number(), oy + c.number()];
  switch (command) {
    case "M": {
      [s.x, s.y] = p();
      [s.sx, s.sy] = [s.x, s.y];
      s.out.push(["M", s.x, s.y]);
      s.open = true;
      s.last = null;
      return;
    }
    case "L":
      return lineTo(s, ...p());
    case "H":
      return lineTo(s, ox + c.number(), s.y);
    case "V":
      return lineTo(s, s.x, oy + c.number());
    case "C":
      return cubicTo(s, [...p(), ...p(), ...p()]);
    case "S":
      return cubicTo(s, [...reflected(s, "C"), ...p(), ...p()]);
    case "Q":
      return quadTo(s, ...p(), ...p());
    case "T":
      return quadTo(s, ...reflected(s, "Q"), ...p());
    case "A":
      return arcTo(s, c, ox, oy);
    default:
      throw c.error(`no command ${command}`);
  }
}

function close(s: State): void {
  if (s.open) s.out.push(["Z"]);
  s.open = false;
  s.x = s.sx;
  s.y = s.sy;
  s.last = null;
}

/** The path data as absolute segments; it throws on data SVG would stop drawing at. */
export function parsePathData(d: string): readonly Segment[] {
  const c = cursor(d);
  const s: State = { x: 0, y: 0, sx: 0, sy: 0, open: false, last: null, out: [] };
  let command: string | null = null;
  while (!c.end()) {
    const named = c.command();
    if (named === null && (command === null || command === "Z" || command === "z"))
      throw c.error("a command is wanted");
    command = named ?? command ?? "";
    const upper = command.toUpperCase();
    if (s.out.length === 0 && upper !== "M") throw c.error("path data begins with a move");
    if (upper === "Z") {
      close(s);
      continue;
    }
    step(s, c, upper, command !== upper);
    // A move's further coordinate pairs are lines, relative after a relative move.
    if (upper === "M") command = command === "M" ? "L" : "l";
  }
  return s.out;
}
