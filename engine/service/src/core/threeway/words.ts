// What stands of a line that two people changed, each in a file of their own: one rule for every format. No sum, day or
// number comes out that neither of them wrote, so a word is never made of two, and changes of both stand only where they
// are clearly apart. Everything else is a clash, and one side's words stand for all of it.
import { diffOf, editsOf, type Edit, type Keyed } from "./diff.ts";

export interface Word extends Keyed {
  /**
   * "word": what stands between two spaces, its commas and signs with it. "sign": one of a script that sets no space
   * between words. "space": what is between words. "object": a picture, a note's mark, which reads as no word.
   */
  readonly kind: "word" | "sign" | "space" | "object";
  /** A place of its own that it stands in, as a field of a form: a change there is clearly apart from any outside. */
  readonly place?: string;
  /** What it reads, where `key` says more. */
  readonly text?: string;
}
export type Span = readonly [from: number, to: number];
/** Words that a side or both have otherwise than `base`, by their places in the three rows. */
export interface Stretch {
  readonly base: Span;
  readonly theirs: Span;
  readonly now: Span;
  /** Who changed it. "both": alike. "clash": each their own way, or too near each other to tell whether both can stand. */
  readonly by: "theirs" | "now" | "both" | "clash";
  /** Of a clash, the side that wrote words into what the other took out: they stand whatever the caller prefers. */
  readonly wrote: "theirs" | "now" | null;
}

/** So many words that nobody changed stand between two changes that are clearly apart, and no digit. */
const APART = 3;
/** Signs of scripts that set no space between words; two of them count as a word. */
export const UNSPACED: RegExp = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Thai}\p{Script=Lao}\p{Script=Khmer}\p{Script=Myanmar}]/u;
/** A space that is not to be broken holds one word together, as "1 250". */
const SPACE = "[^\\S\\u00a0\\u202f\\u2007]+";
const PIECES = new RegExp(`(${SPACE})|(${UNSPACED.source})|(?:(?!${SPACE}|${UNSPACED.source}).)+`, "gsu");
const DIGIT = /\p{N}/u;

/** A text as its words and what stands between them. */
export const wordsOf = (text: string): Word[] => [...text.matchAll(PIECES)].map((m) => ({ key: m[0], kind: m[1] !== undefined ? "space" : m[2] !== undefined ? "sign" : "word" }));

/** A word with the space before it, by their places in the row; the last unit is the line's end. */
interface Unit extends Keyed {
  readonly kind: Word["kind"] | "end";
  readonly space: number;
  readonly word: number;
  /** The space as it is written. */
  readonly before: string;
  readonly place: string;
  readonly text: string;
}
function unitsOf(row: readonly Word[]): Unit[] {
  const out: Unit[] = [];
  let space = 0;
  const add = (key: string, kind: Unit["kind"], word: number): void => {
    out.push({ key, kind, space, word, before: reads(row.slice(space, word)), place: row[word]?.place ?? "", text: row[word]?.text ?? key });
    space = word + 1;
  };
  row.forEach((w, i) => {
    if (w.kind !== "space") add(w.key, w.kind, i);
  });
  add("\u0000", "end", row.length);
  return out;
}
const reads = (some: readonly Keyed[]): string => some.map((w) => w.key).join("\u0000");
const weigh = ({ kind }: Unit): number => (kind === "word" ? 1 : kind === "sign" ? 0.5 : 0);
const lettersOf = (key: string): number => (/[\p{L}\p{N}]/u.test(key) ? 2 + Math.min(key.length, 8) : 1);
const lettersIn = (some: readonly Unit[]): string => some.flatMap((u) => (writes([u]) ? [u.key] : [])).join("").replaceAll("\u0000", "");
const writes = (some: readonly Unit[]): boolean => some.some((u) => u.kind === "word" || u.kind === "sign");

/** One side's units against those of `base`. */
interface Side {
  readonly units: readonly Unit[];
  readonly edits: readonly Edit[];
  readonly at: Int32Array;
  /** The units of `base` before which it has another space. */
  readonly spaced: ReadonlySet<number>;
  /** An edit that leaves the words as they read: a picture, a note's mark, a tab or a space within what stood there. */
  readonly wordless: (e: Edit) => boolean;
}
/** Which word of a side a word of `base` is, by their places, where the file itself says so; -1 for none. */
export type Placed = (word: number) => number;
function sideOf(base: readonly Unit[], row: readonly Word[], placed: Placed | null): Side {
  const units = unitsOf(row);
  const by = new Map(units.map((u, k) => [u.word, k] as const));
  const known = placed === null ? null : editsOf(Int32Array.from(base, (u, k) => (k === base.length - 1 ? units.length - 1 : (by.get(placed(u.word)) ?? -1))), units.length);
  // Words put in or taken out beside the same words can lie to either side of them: two hands' one edit is found at one place.
  const edits: Edit[] = [];
  for (const e of known ?? diffOf(base, units, lettersOf).edits) {
    let { from, to, a, b } = e;
    const least = (edits.at(-1)?.to ?? -1) + 1;
    const last = (): string | undefined => (from === to ? units[b - 1]?.key : base[to - 1]?.key);
    if (known === null && (from === to || a === b)) while (from > least && last() === base[from - 1]?.key) [from, to, a, b] = [from - 1, to - 1, a - 1, b - 1];
    edits.push({ from, to, a, b });
  }
  const at = new Int32Array(base.length).fill(-1);
  let [i, j] = [0, 0];
  for (const e of [...edits, { from: base.length, to: base.length, a: units.length, b: units.length }]) {
    while (i < e.from) at[i++] = j++;
    [i, j] = [e.to, e.b];
  }
  const spaced = new Set(base.flatMap((u, k) => ((at[k] ?? -1) >= 0 && units[at[k] as number]?.before !== u.before ? [k] : [])));
  return { units, edits, at, spaced, wordless: (e) => lettersIn(base.slice(e.from, e.to)) === lettersIn(units.slice(e.a, e.b)) };
}

/** The changed stretches of a line, in their order. `placed`: where a side's own marks say which word is which. */
export function stretchesOf(base: readonly Word[], theirs: readonly Word[], now: readonly Word[], placed: { readonly theirs: Placed | null; readonly now: Placed | null } = { theirs: null, now: null }): Stretch[] {
  const B = unitsOf(base);
  const [T, N] = [sideOf(B, theirs, placed.theirs), sideOf(B, now, placed.now)];
  const written = (s: Side, e: Edit): string => s.units.slice(e.a, e.b).map((u, k) => (k === 0 ? u.key : `${u.before}\u0001${u.key}`)).join("\u0001");
  const twin = new Map<Edit, Edit>();
  for (const t of T.edits) {
    const n = N.edits.find((x) => x.from === t.from && x.to === t.to);
    if (n !== undefined && written(T, t) === written(N, n)) twin.set(t, n).set(n, t);
  }
  // By place in `base`, how many words before it nobody changed, and how many hold a digit.
  const changed = new Set([...T.edits, ...N.edits].flatMap((e) => Array.from({ length: e.to - e.from }, (_, k) => e.from + k)));
  const [still, digits] = [[0], [0]];
  B.forEach((u, i) => {
    still.push((still[i] ?? 0) + (changed.has(i) ? 0 : weigh(u)));
    digits.push((digits[i] ?? 0) + (writes([u]) && DIGIT.test(u.text) ? 1 : 0));
  });
  const between = (of: readonly number[], from: number, to: number): number => (of[to] ?? 0) - (of[from] ?? 0);
  /** Whether something that is no word is in the way of a change from `from` to `to`: inside it, or taken out by it. */
  const within = (e: Edit, from: number, to: number): boolean => (e.from < e.to ? e.from < to && e.to > from : from < e.from && e.to < to);
  /** The one place that a change stands in; null for one that goes over several. */
  const placeOf = (s: Side, e: Edit): string | null => {
    const all = new Set([...B.slice(e.from, e.to), ...s.units.slice(e.a, e.b)].filter((u) => u.kind !== "end").map((u) => u.place));
    return all.size === 1 ? ([...all][0] ?? null) : null;
  };
  const near = (t: Edit, n: Edit): boolean => {
    const [p, q] = [placeOf(T, t), placeOf(N, n)];
    if (p !== null && q !== null && p !== q) return false;
    if (T.wordless(t)) return within(t, n.from, n.to) || within(n, t.from, t.to);
    if (N.wordless(n)) return within(n, t.from, t.to);
    const [end, start] = [Math.min(t.to, n.to), Math.max(t.from, n.from)];
    return start <= end || between(still, end, start) < APART || between(digits, end, start) > 0;
  };
  const sides = [T, N] as const;
  let clashes: Span[] = [];
  for (const t of T.edits) for (const n of N.edits) if (!twin.has(t) && !twin.has(n) && near(t, n)) clashes.push([Math.min(t.from, n.from), Math.max(t.to, n.to)]);
  const touches = (s: Side, e: Edit, [from, to]: Span): boolean =>
    s.wordless(e) && e.from < e.to ? within(e, from, to) : e.from <= to && e.to >= from;
  // A stretch takes in every change that it touches, and with it what that one touches.
  for (let size = -1; size !== clashes.reduce((sum, [from, to]) => sum + to - from + 1, 0); ) {
    size = clashes.reduce((sum, [from, to]) => sum + to - from + 1, 0);
    const wide = clashes.map((c) => sides.reduce((d, s) => s.edits.filter((e) => touches(s, e, c)).reduce<Span>(([from, to], e) => [Math.min(from, e.from), Math.max(to, e.to)], d), c));
    clashes = [];
    for (const c of wide.sort((p, q) => p[0] - q[0] || p[1] - q[1])) {
      const last = clashes.at(-1);
      if (last !== undefined && c[0] <= last[1]) clashes[clashes.length - 1] = [last[0], Math.max(last[1], c[1])];
      else clashes.push(c);
    }
  }
  const inClash = (s: Side, e: Edit): boolean => clashes.some((c) => touches(s, e, c));

  /**
   * Units [from, to) of `base` in a side's row, with what that side wrote at the ends that are its own. What it put in
   * beside them by a change of its own, as a picture, is outside: of two at one place, `now`'s comes first.
   */
  const across = (s: Side, [from, to]: Span, own: (e: Edit) => boolean): Span => {
    const [first, last] = [s.edits.find((e) => own(e) && e.from === from), s.edits.findLast((e) => own(e) && e.to === to)];
    const beside = s.edits.find((e) => !own(e) && e.from === to);
    const end = last?.b ?? (beside !== undefined && !(s === N && from === to && beside.from === beside.to) ? beside.a : (s.at[to] ?? 0));
    return [first?.a ?? (from === to ? end : (s.at[from] ?? 0)), end];
  };
  const spacedBy = new Set<number>();
  const out: Stretch[] = [];
  const add = (c: Span, by: Stretch["by"], wrote: Stretch["wrote"], own: (s: Side, e: Edit) => boolean): void => {
    const [t, n] = [across(T, c, (e) => own(T, e)), across(N, c, (e) => own(N, e))];
    const rows = [[B, c], [T.units, t], [N.units, n]] as const;
    // The space before the first word is no part of the change where whoever made it left it, and the one after the last is where not.
    const plain = rows.every(([units, [from, to]]) => from < to && ((by === "theirs" && units === N.units) || (by === "now" && units === T.units) || units[from]?.before === B[c[0]]?.before));
    const after = by === "clash" || by === "both" ? sides.some((s) => s.spaced.has(c[1])) : (by === "theirs" ? T : N).spaced.has(c[1]);
    // Where the other side put a picture right there, the space is told by itself.
    const tail = after && !sides.some((s) => s.edits.some((e) => e.from === c[1] && !own(s, e)));
    if (tail) spacedBy.add(c[1]);
    for (let k = c[0]; k < c[1]; k++) if (k > c[0] || !plain || by === "clash") spacedBy.add(k);
    const [b, x, y] = rows.map(([units, [from, to]]): Span => {
      const start = (plain ? units[from]?.word : units[from]?.space) ?? 0;
      return [start, tail ? (units[to]?.word ?? start) : from < to ? (units[to - 1]?.word ?? 0) + 1 : start];
    }) as [Span, Span, Span];
    const alike = by === "clash" && reads(theirs.slice(...x)) === reads(now.slice(...y));
    out.push({ base: b, theirs: x, now: y, by: alike ? "both" : by, wrote: alike ? null : wrote });
  };
  for (const c of clashes) {
    const [t, n] = sides.map((s) => s.edits.filter((e) => !twin.has(e) && touches(s, e, c))) as [Edit[], Edit[]];
    const [typedT, typedN] = [t.some((e) => writes(T.units.slice(e.a, e.b))), n.some((e) => writes(N.units.slice(e.a, e.b)))];
    const into = (typed: readonly Edit[], gone: readonly Edit[]): boolean => typed.some((e) => gone.some((g) => g.from <= e.from && e.to <= g.to && g.to > g.from));
    add(c, "clash", typedT && !typedN && into(t, n) ? "theirs" : typedN && !typedT && into(n, t) ? "now" : null, (s, e) => touches(s, e, c));
  }
  for (const s of sides)
    for (const e of s.edits) {
      const other = twin.get(e);
      if (!inClash(s, e) && (other === undefined || s === T)) add([e.from, e.to], other !== undefined ? "both" : s === T ? "theirs" : "now", null, (_, x) => x === e || x === other);
    }
  // Another space alone, as where a line was cut in two.
  B.forEach((u, k) => {
    if (spacedBy.has(k) || !(T.spaced.has(k) || N.spaced.has(k))) return;
    const [t, n] = sides.map((s) => s.units[(s.at[k] ?? -1) >= 0 ? (s.at[k] as number) : (s.edits.find((e) => e.from === k && e.to > k)?.a ?? 0)]) as [Unit, Unit];
    // Beside a picture that somebody put in there, the space stays as `now` has it.
    const beside = sides.some((s) => s.edits.some((e) => e.from === k && e.to === k));
    // Two other spaces at one place are no matter for anybody: that of `now` stays.
    const by = beside || t.before === n.before || (T.spaced.has(k) && N.spaced.has(k)) ? "both" : T.spaced.has(k) ? "theirs" : "now";
    out.push({ base: [u.space, u.word], theirs: [t.space, t.word], now: [n.space, n.word], by, wrote: null });
  });
  return out.sort((p, q) => p.base[0] - q.base[0] || p.base[1] - q.base[1] || p.now[0] - q.now[0]);
}

/** What stands of a clash, and what each side has there. */
export interface TextClash {
  readonly base: string;
  readonly theirs: string;
  readonly now: string;
  readonly stands: "theirs" | "now";
}
/** A line of plain text in three versions made one. `prefer`: whose words stand where the two clash. */
export function joinedText(base: string, theirs: string, now: string, prefer: "theirs" | "now"): { readonly text: string; readonly clashes: readonly TextClash[] } {
  const [b, t, n] = [wordsOf(base), wordsOf(theirs), wordsOf(now)];
  const text = (some: readonly Word[], [from, to]: Span): string => some.slice(from, to).map((w) => w.key).join("");
  const clashes: TextClash[] = [];
  let out = "";
  let at = 0;
  for (const s of stretchesOf(b, t, n)) {
    out += text(n, [at, s.now[0]]);
    at = s.now[1];
    const stands = s.by === "theirs" ? "theirs" : s.by === "clash" ? (s.wrote ?? prefer) : "now";
    out += stands === "theirs" ? text(t, s.theirs) : text(n, s.now);
    if (s.by === "clash") clashes.push({ base: text(b, s.base), theirs: text(t, s.theirs), now: text(n, s.now), stands });
  }
  return { text: out + text(n, [at, n.length]), clashes };
}
