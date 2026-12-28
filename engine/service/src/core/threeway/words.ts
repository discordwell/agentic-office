// What stands of a line that two people changed, each in a file of their own: one rule for every format. No sum, day or
// number comes out that neither of them wrote, so a word is never made of two, and changes of both stand only where they
// are clearly apart. Everything else is a clash, and one side's words stand for all of it.
import { diffOf, editsOf, type Edit, type Keyed } from "./diff.ts";
import { coreOf, FIGURE, valuesIn } from "./values.ts";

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

/**
 * So many words that nobody changed stand between two changes that are clearly apart, and never a digit. Fewer do where
 * neither side changed a figure: two, or a comma or the end of a sentence.
 */
const APART = 3;
const APART_IN_WORDS = 2;
/** So many other words are at most between two parts of one value. */
const GOES_ON = 3;
/** What parts a line, at the end of a word. */
const PAUSE = /[,;:.!?…]["'’”»)\]]*$/u;
const FULL_STOP = /[.!?…]["'’”»)\]]*$/u;
/** "a.m." and "z.B." end no sentence. */
const SHORTENED = /^\P{L}*(?:\p{L}\.){2,}$/u;
/** The end of a paragraph, a space between two words of a line that is several. */
export const PARAGRAPH = "\u2029";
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
  /** By the first unit of a paragraph of `base`, the words put in before it, behind the end of the paragraph above. */
  readonly behind: ReadonlyMap<number, Edit>;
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
  const behind = new Map(edits.flatMap((e) => (e.from === e.to && spaced.has(e.from) && base[e.from]?.before.includes(PARAGRAPH) === true && units[e.a]?.before === base[e.from]?.before ? [[e.from, e] as const] : [])));
  return { units, edits, at, spaced, behind, wordless: (e) => lettersIn(base.slice(e.from, e.to)) === lettersIn(units.slice(e.a, e.b)) };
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
  /** 1 where the word at that end of an edit is the one that stood there, but for the signs on it. */
  const kept = (s: Side, e: Edit, at: "first" | "last"): number => {
    const [was, is] = at === "first" ? [B[e.from], s.units[e.a]] : [B[e.to - 1], s.units[e.b - 1]];
    return e.from < e.to && e.a < e.b && was?.kind === "word" && is?.kind === "word" && coreOf(was.text) !== "" && coreOf(was.text) === coreOf(is.text) ? 1 : 0;
  };
  /** Whether a comma or a full stop that nobody changed is between an edit and what begins at `to`. */
  const paused = (s: Side, e: Edit, to: number): boolean => {
    const own = PAUSE.exec(B[e.to - 1]?.text ?? "")?.[0];
    if (e.from < e.to && e.a < e.b && own !== undefined && PAUSE.exec(s.units[e.b - 1]?.text ?? "")?.[0] === own) return true;
    return B.slice(e.to, to).some((u) => u.kind === "word" && PAUSE.test(u.text));
  };
  const plainWords = (from: number, to: number): number => B.slice(from, to).filter((u, k) => u.kind === "word" && !changed.has(from + k)).length;
  const figures = (s: Side, e: Edit): boolean => [...B.slice(e.from + kept(s, e, "first"), e.to), ...s.units.slice(e.a + kept(s, e, "first"), e.b)].some((u) => writes([u]) && FIGURE.test(u.text));
  let valueAt: ReturnType<typeof valuesIn> | null = null;
  /**
   * Whether both edits took out a part of a value in one sentence, one of them in words: together they would make a third.
   * A figure and a word are parts of one only where it goes on from one to the other, as in "the 14th day of May".
   */
  const oneValue = (first: Edit, second: Edit, p: number, q: number): boolean => {
    const value = (valueAt ??= valuesIn(B.map((u) => (u.kind === "word" || u.kind === "sign" ? u.text : ""))));
    const took = (from: number, to: number): readonly [figure: boolean, words: boolean] => {
      const at = Array.from({ length: Math.max(0, to - from) }, (_, k) => from + k).filter((i) => writes([B[i] as Unit]));
      return [at.some((i) => FIGURE.test(B[i]?.text ?? "")), at.some((i) => value(i) === "value")];
    };
    const [a, b] = [took(first.from, Math.min(first.to, p)), took(Math.max(second.from, q), second.to)];
    if (!((a[1] && (b[0] || b[1])) || (b[1] && a[0]))) return false;
    if (!(a[1] && b[1])) {
      let apart = 0;
      for (let i = p; i < q; i++) {
        apart = FIGURE.test(B[i]?.text ?? "") || value(i) !== null ? 0 : apart + (writes([B[i] as Unit]) ? 1 : 0);
        if (apart > GOES_ON) return false;
      }
    }
    return !B.slice(first.from, second.from).some((u, k, some) => {
      const next = (some[k + 1] ?? B[second.from])?.text ?? "";
      return FULL_STOP.test(u.text) && !SHORTENED.test(u.text) && !/^\P{L}*\p{Ll}/u.test(next);
    });
  };
  /** The one place that a change stands in; null for one that goes over several. */
  const placeOf = (s: Side, e: Edit): string | null => {
    const all = new Set([...B.slice(e.from, e.to), ...s.units.slice(e.a, e.b)].filter((u) => u.kind !== "end").map((u) => u.place));
    return all.size === 1 ? ([...all][0] ?? null) : null;
  };
  const near = (t: Edit, n: Edit): boolean => {
    const [its, mine] = [placeOf(T, t), placeOf(N, n)];
    if (its !== null && mine !== null && its !== mine) return false;
    if (T.wordless(t)) return within(t, n.from, n.to) || within(n, t.from, t.to);
    if (N.wordless(n)) return within(n, t.from, t.to);
    const [end, start] = [Math.min(t.to, n.to), Math.max(t.from, n.from)];
    if (t.from < n.to && n.from < t.to) return true;
    const [[L, first], [R, second]] = t.from < n.from || (t.from === n.from && t.to <= n.to) ? ([[T, t], [N, n]] as const) : ([[N, n], [T, t]] as const);
    if (first.from === second.from && first.to === second.to) return true;
    // A word that only got or lost a sign, or words behind it, is the word it was.
    const [p, q] = [end - kept(L, first, "last"), start + kept(R, second, "first")];
    if (between(digits, p, q) > 0) return true;
    const [words, pause] = [between(still, end, start) + (end - p) + (q - start), paused(L, first, second.from)];
    if (start <= end && !pause && words < APART_IN_WORDS) return true;
    if (words < APART && !((plainWords(end, start) + (end - p) + (q - start) >= APART_IN_WORDS || pause) && !figures(L, first) && !figures(R, second))) return true;
    return oneValue(first, second, p, q);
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
  /** Words that one side alone put in at the beginning of a paragraph, whose end above them is none of the change. */
  const begun = (s: Side, k: number): Edit | undefined => {
    const e = s.behind.get(k);
    return e === undefined || twin.has(e) || inClash(s, e) ? undefined : e;
  };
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
      if (begun(s, e.from) === e) {
        const at = (x: Side): Span => ((w) => [w, w])(x.units[x.at[e.from] ?? 0]?.word ?? 0);
        const own: Span = [s.units[e.a]?.word ?? 0, s.units[e.b]?.word ?? 0];
        out.push({ base: ((w): Span => [w, w])(B[e.from]?.word ?? 0), theirs: s === T ? own : at(T), now: s === N ? own : at(N), by: s === T ? "theirs" : "now", wrote: null });
        continue;
      }
      if (!inClash(s, e) && (other === undefined || s === T)) add([e.from, e.to], other !== undefined ? "both" : s === T ? "theirs" : "now", null, (_, x) => x === e || x === other);
    }
  // Another space alone, as where a line was cut in two.
  B.forEach((u, k) => {
    const isSpaced = (s: Side): boolean => s.spaced.has(k) && begun(s, k) === undefined;
    if (spacedBy.has(k) || !(isSpaced(T) || isSpaced(N))) return;
    const [t, n] = sides.map((s) => s.units[begun(s, k)?.a ?? ((s.at[k] ?? -1) >= 0 ? (s.at[k] as number) : (s.edits.find((e) => e.from === k && e.to > k)?.a ?? 0))]) as [Unit, Unit];
    // Beside a picture that somebody put in there, the space stays as `now` has it. Two paragraphs made one are so whatever was typed there.
    const beside = !u.before.includes(PARAGRAPH) && sides.some((s) => s.edits.some((e) => e.from === k && e.to === k));
    // Two other spaces at one place are no matter for anybody: that of `now` stays.
    const by = beside || t.before === n.before || (isSpaced(T) && isSpaced(N)) ? "both" : isSpaced(T) ? "theirs" : "now";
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
