// A preset shape's guide formulas (ECMA-376 Part 1, 20.1.9.11 a:gd), worked out for one width and height: the named
// numbers a shape's connection sites stand at and its paths run through. Angles are in 60,000ths of a degree,
// clockwise from the right.

/** A shape's named numbers as its definition writes them: its adjusts and its guides, each in terms of those before. */
export interface GuideForm {
  readonly av?: Readonly<Record<string, number>>;
  readonly gd?: readonly (readonly [name: string, formula: string])[];
}

/** A shape's connection sites as its definition writes them: each one's angle, x and y, by guide or as a number. */
export interface SiteForm extends GuideForm {
  readonly cxn: readonly (readonly [angle: string, x: string, y: string])[];
}

export const TURN = 21_600_000;
const rad = (a: number): number => (a / TURN) * 2 * Math.PI;
const angle = (r: number): number => (r / (2 * Math.PI)) * TURN;

type Formula = (a: number, b: number, c: number) => number;
const FORMULAS: Readonly<Record<string, Formula>> = {
  "*/": (a, b, c) => (c === 0 ? 0 : (a * b) / c),
  "+-": (a, b, c) => a + b - c,
  "+/": (a, b, c) => (c === 0 ? 0 : (a + b) / c),
  "?:": (a, b, c) => (a > 0 ? b : c),
  abs: (a) => Math.abs(a),
  at2: (a, b) => angle(Math.atan2(b, a)),
  cat2: (a, b, c) => a * Math.cos(Math.atan2(c, b)),
  cos: (a, b) => a * Math.cos(rad(b)),
  max: (a, b) => Math.max(a, b),
  min: (a, b) => Math.min(a, b),
  mod: (a, b, c) => Math.hypot(a, b, c),
  pin: (a, b, c) => (b < a ? a : b > c ? c : b),
  sat2: (a, b, c) => a * Math.sin(Math.atan2(c, b)),
  sin: (a, b) => a * Math.sin(rad(b)),
  sqrt: (a) => Math.sqrt(a),
  tan: (a, b) => a * Math.tan(rad(b)),
  val: (a) => a,
};

/** The guides every shape has (20.1.9.11): its sides, middles, and its width, height and shorter side divided. */
function builtIn(name: string, w: number, h: number): number | undefined {
  const [ss, ls] = [Math.min(w, h), Math.max(w, h)];
  const sides: Readonly<Record<string, number>> = {
    ...{ l: 0, t: 0, r: w, b: h, w, h, hc: w / 2, vc: h / 2, ss, ls },
  };
  if (name in sides) return sides[name];
  const [, side, by] = /^(w|h|ss)d(\d+)$/u.exec(name) ?? [];
  if (side !== undefined) return (sides[side] ?? 0) / Number(by);
  const [, times, part] = /^(\d*)cd(\d+)$/u.exec(name) ?? [];
  return part === undefined ? undefined : ((times === "" ? 1 : Number(times)) * TURN) / Number(part);
}

export interface LocalSite {
  readonly x: number;
  readonly y: number;
  /** The way a line leaves it, clockwise from the right. */
  readonly angle: number;
}

/** What a word of a shape's definition says for a shape `w` wide and `h` high, its adjusts in place of its own. */
export function guidesIn(
  form: GuideForm,
  adjusts: Readonly<Record<string, number>>,
  w: number,
  h: number,
): (word: string | undefined) => number {
  const known = new Map(Object.entries({ ...form.av, ...adjusts }));
  const at = (word: string | undefined): number => {
    if (word === undefined) return 0;
    const number = Number(word);
    return Number.isNaN(number) ? (known.get(word) ?? builtIn(word, w, h) ?? 0) : number;
  };
  for (const [name, formula] of form.gd ?? []) {
    const [op = "", a, b, c] = formula.split(" ");
    known.set(name, FORMULAS[op]?.(at(a), at(b), at(c)) ?? 0);
  }
  return at;
}

/** The sites of a shape `w` wide and `h` high, in its own space, its adjusts in place of the definition's. */
export function sitesIn(
  form: SiteForm,
  adjusts: Readonly<Record<string, number>>,
  w: number,
  h: number,
): LocalSite[] {
  const at = guidesIn(form, adjusts, w, h);
  return form.cxn.map(([ang, x, y]) => ({ x: at(x), y: at(y), angle: at(ang) }));
}
