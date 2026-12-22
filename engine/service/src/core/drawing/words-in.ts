// Words that stand in the middle of a shape are the shape's own, as a person types them, so that they move with it and
// a new word needs no second box; texts one under another on one line of alignment are one text. SVG has neither, so a
// drawing typed in it gives each line of words an element of its own.
import { isGroundAt } from "./fills.ts";
import { upright, type DrawnPart, type DrawnShape, type DrawnText, type Area } from "./model.ts";
import { pitchOf, sizeOf } from "./svg-words.ts";

/** How far off a shape's middle words may stand and be meant in it: a share of the shape, or of the words' size. */
const OFF = { across: 0.05, down: 0.12, size: 0.4 };
/** A shape this many times as high as the words is a ground they stand on, not a box for them. */
const GROUND = 8;
/** Lines further apart than this share of their size, past a single line's pitch, are texts of their own. */
const APART = 0.35;

const anchorX = (t: DrawnText): number =>
  t.at.x + (t.align === "start" ? 0 : t.align === "middle" ? t.at.w / 2 : t.at.w);

/** Two texts one right under the other as one; null where they are not. */
function under(a: DrawnText, b: DrawnText, ascent: number): DrawnText | null {
  const [last, next] = [a.words.at(-1), b.words[0]];
  if (last === undefined || next === undefined || a.align !== b.align) return null;
  if (a.at.turn !== 0 || b.at.turn !== 0 || a.name !== null || b.name !== null) return null;
  if (Math.abs(anchorX(a) - anchorX(b)) > 0.6) return null;
  const [above, below] = [sizeOf(last), sizeOf(next)];
  const foot = a.at.y + a.at.h - (1.2 - ascent) * above;
  const lead = b.at.y + ascent * below - foot - pitchOf(ascent, above, below);
  if (lead < -0.3 * below || lead > APART * Math.min(above, below)) return null;
  const x = Math.min(a.at.x, b.at.x);
  const w = Math.max(a.at.x + a.at.w, b.at.x + b.at.w) - x;
  const h = b.at.y + b.at.h - a.at.y;
  return { ...a, at: { x, y: a.at.y, w, h, turn: 0 }, words: [...a.words, { ...next, lead }, ...b.words.slice(1)] };
}

function stacked(parts: readonly DrawnPart[], ascent: number): DrawnPart[] {
  const out: DrawnPart[] = [];
  for (const p of parts) {
    const last = out.at(-1);
    const one = p.kind === "text" && last?.kind === "text" ? under(last, p, ascent) : null;
    if (one === null) out.push(p);
    else out[out.length - 1] = one;
  }
  return out;
}

const holds = (a: Area, b: Area, slack: number): boolean =>
  b.x >= a.x - slack && b.y >= a.y - slack && b.x + b.w <= a.x + a.w + slack && b.y + b.h <= a.y + a.h + slack;
const meets = (a: Area, b: Area): boolean =>
  a.x < b.x + b.w && b.x < a.x + a.w && a.y < b.y + b.h && b.y < a.y + a.h;

/** The part of a text its letters fill: from the top of its first line's capitals to its last line's foot. */
function inkOf(t: DrawnText, ascent: number): Area {
  const [top, last] = [t.words[0], t.words.at(-1)];
  const [a, z] = [top === undefined ? 0 : sizeOf(top), last === undefined ? 0 : sizeOf(last)];
  const y = t.at.y + (ascent - 0.72) * a;
  return { x: t.at.x, y, w: t.at.w, h: t.at.y + t.at.h - (1.2 - ascent) * z - y };
}

/** Whether a shape has a middle for words: closed, and none in it yet. */
const takesWords = (p: DrawnPart): p is DrawnShape =>
  p.kind === "shape" &&
  p.words.length === 0 &&
  p.geometry.kind !== "line" &&
  p.geometry.kind !== "arc" &&
  (p.geometry.kind !== "path" || p.geometry.segments.at(-1)?.[0] === "Z");

function isIn(s: DrawnShape, t: DrawnText, ascent: number): boolean {
  if (s.at.turn !== t.at.turn || t.name !== null) return false;
  const [ink, size] = [inkOf(t, ascent), Math.max(...t.words.map(sizeOf))];
  const [dx, dy] = [s.at.x + s.at.w / 2 - (ink.x + ink.w / 2), s.at.y + s.at.h / 2 - (ink.y + ink.h / 2)];
  return (
    holds(s.at, ink, 0.02 * s.at.w) &&
    s.at.h <= GROUND * ink.h &&
    Math.abs(dx) <= Math.max(1, OFF.across * s.at.w) &&
    Math.abs(dy) <= Math.max(OFF.size * size, OFF.down * s.at.h)
  );
}

/** The width a shape's words have before they wrap: an oval's is the square inside it. */
const roomIn = (s: DrawnShape): number =>
  0.97 * s.at.w * (s.geometry.kind === "preset" && s.geometry.prst === "ellipse" ? Math.SQRT1_2 : 1);

const shapesIn = (p: DrawnPart): DrawnShape[] =>
  p.kind === "group" ? p.parts.flatMap(shapesIn) : p.kind === "shape" ? [p] : [];

/** The fill words stand on: that of the topmost shape behind their middle. */
function groundOf(behind: readonly DrawnPart[], t: DrawnText): DrawnText["on"] {
  const [x, y] = [t.at.x + t.at.w / 2, t.at.y + t.at.h / 2];
  return behind.flatMap(shapesIn).findLast((s) => s.fill !== null && isGroundAt(s, x, y))?.fill ?? null;
}

/**
 * The parts with the words that stand in a shape of theirs put in it. `behind`: what is drawn before them outside this
 * list, a group's surroundings.
 */
export function wordsIn(parts: readonly DrawnPart[], ascent: number, behind: readonly DrawnPart[] = []): DrawnPart[] {
  const out: DrawnPart[] = [];
  for (const p of stacked(parts, ascent)) {
    if (p.kind === "group") out.push({ ...p, parts: wordsIn(p.parts, ascent, [...behind, ...out]) });
    if (p.kind === "shape") out.push(p);
    if (p.kind !== "text") continue;
    const ink = inkOf(p, ascent);
    // Only the topmost thing under the words can hold them: what is drawn over a shape would hide its words.
    const k = out.findLastIndex((s) => partMeets(s, ink));
    const s = out[k];
    if (s !== undefined && takesWords(s) && isIn(s, p, ascent)) out[k] = { ...s, words: p.words, tight: p.at.w > roomIn(s) };
    else out.push({ ...p, on: groundOf([...behind, ...out], p) });
  }
  return out;
}

/** Whether a part is under or over some of the words: a line or a text by its box, a shape by what it fills. */
const partMeets = (p: DrawnPart, r: Area): boolean => {
  if (p.kind === "group") return p.parts.some((x) => partMeets(x, r));
  if (!meets(upright(p.at), r)) return false;
  if (p.kind === "text" || p.geometry.kind === "line") return true;
  const across = [0.02, 0.25, 0.5, 0.75, 0.98];
  return across.some((i) => across.some((j) => isGroundAt(p, r.x + i * r.w, r.y + j * r.h)));
};
