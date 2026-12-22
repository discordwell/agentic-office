// Characters as a page draws them, from its left to its right, in the order they are read. Hebrew and Arabic letters
// run to the left, and words of other letters and every number among them run to the right (the Unicode Bidirectional
// Algorithm, UAX 9, taken backwards: a PDF holds what it gave, not what went in). Where one drawing comes from two
// orders ("Club 18" in a Hebrew line is also "18 Club"), a number goes with the words it follows.
import { runsLeft } from "../../styles/direction.ts";

/** A character with where it is drawn, its left and its right. */
export interface Drawn {
  readonly ch: string;
  readonly x0: number;
  readonly x1: number;
  /** How far it stands over the line, as a note's number does; absent: on it. */
  readonly rise?: number;
}

const LETTER = /\p{L}/u;
const DIGIT = /\p{Nd}/u;
const MARK = /\p{M}/u;
const LAM_ALEF = /^\u0644[\u0622\u0623\u0625\u0627]$/u;
/** Signs that part a number's figures and stay in it, and signs beside it that go with it. */
const IN_NUMBER = /[.,:/\u2010\u2011-]/u;
const BY_NUMBER = /[%\u2030$\u20ac\u00a3\u20aa\u00b0]/u;

/** A letter with its points and vowel signs, or the letters one glyph draws, in the order they are read. */
type Cluster<T extends Drawn> = { readonly glyphs: readonly T[]; readonly kind: "left" | "right" | "digit" | "other" };

const kindOf = (ch: string): Cluster<Drawn>["kind"] =>
  runsLeft(ch) ? "left" : LETTER.test(ch) ? "right" : DIGIT.test(ch) ? "digit" : "other";

/** The letters one glyph draws, as lam and alef: PDFium gives those of a line that runs left last first. */
function oneGlyph<T extends Drawn>(glyphs: readonly T[]): T[] {
  const turned = [...glyphs].reverse();
  return LAM_ALEF.test(glyphs.map((g) => g.ch).join("")) ? [...glyphs] : turned;
}

function clustersOf<T extends Drawn>(glyphs: readonly T[]): Cluster<T>[] {
  const same = (a: T, b: T): boolean => runsLeft(a.ch) && runsLeft(b.ch) && a.x1 > a.x0 && Math.abs(a.x0 - b.x0) + Math.abs(a.x1 - b.x1) < 0.02;
  const groups: T[][] = [];
  for (const g of glyphs.filter((x) => !MARK.test(x.ch))) {
    const last = groups.at(-1);
    if (last?.[0] !== undefined && same(last[0], g)) last.push(g);
    else groups.push([g]);
  }
  const clusters = groups.map((g) => ({ glyphs: g.length > 1 ? oneGlyph(g) : g, kind: kindOf(g[0]?.ch ?? "") }));
  // A point or a vowel sign goes after the letter it is drawn over or under.
  for (const m of glyphs.filter((x) => MARK.test(x.ch))) {
    const mid = (m.x0 + m.x1) / 2;
    const off = (c: Cluster<T>): number => {
      const g = c.glyphs[0];
      return g === undefined || c.kind === "other" ? Infinity : Math.max(0, g.x0 - mid, mid - g.x1);
    };
    const at = clusters.reduce((best, c, k) => (off(c) < off(clusters[best] ?? c) ? k : best), 0);
    const c = clusters[at];
    if (c === undefined) clusters.push({ glyphs: [m], kind: "other" });
    else clusters[at] = { ...c, glyphs: [...c.glyphs, m] };
  }
  return clusters;
}

/** Where the number that starts at `k` ends, its inner signs and those beside it counted in. */
function numberEnd(cs: readonly Cluster<Drawn>[], k: number, arabic: boolean): number {
  const ch = (i: number): string => cs[i]?.glyphs[0]?.ch ?? "";
  let end = k + 1;
  const level = (i: number): number => cs[i]?.glyphs[0]?.rise ?? 0;
  for (;;) {
    if (cs[end]?.kind !== "digit" ? cs[end + 1]?.kind === "digit" && level(end + 1) !== level(k) : level(end) !== level(k)) break;
    const inner = IN_NUMBER.test(ch(end)) && !(arabic && !/[.,:/]/u.test(ch(end)));
    if (cs[end]?.kind === "digit") end += 1;
    else if (inner && cs[end + 1]?.kind === "digit") end += 2;
    else break;
  }
  while (!arabic && level(end) === level(k) && BY_NUMBER.test(ch(end))) end += 1;
  return end;
}

/** The stretches of a line that runs left which are drawn to the right: other letters with what stands among them, and numbers. */
function keptRuns(cs: readonly Cluster<Drawn>[]): [from: number, to: number][] {
  const arabic = cs.some((c) => /\p{Script=Arabic}/u.test(c.glyphs[0]?.ch ?? ""));
  const out: [number, number][] = [];
  for (let k = 0; k < cs.length; ) {
    const kind = cs[k]?.kind;
    if (kind === "right") {
      let end = k + 1;
      for (let j = end; j < cs.length && cs[j]?.kind !== "left"; j++)
        if (cs[j]?.kind === "right") end = j + 1;
        else if (cs[j]?.kind === "digit") {
          end = numberEnd(cs, j, arabic);
          j = end - 1;
        }
      out.push([k, end]);
      k = end;
    } else if (kind === "digit" || (!arabic && BY_NUMBER.test(cs[k]?.glyphs[0]?.ch ?? "") && cs[k + 1]?.kind === "digit")) {
      const end = numberEnd(cs, kind === "digit" ? k : k + 1, arabic);
      out.push([k, end]);
      k = end;
    } else k++;
  }
  return out;
}

const OPENS = "([{<\u00ab";
const CLOSES = ")]}>\u00bb";

/**
 * Brackets among or beside letters that run left, each as it opens or closes: a PDF names the shape it draws, or the bracket it
 * stands for. One after a space or first is an opening one, one before a space, a stop or last a closing one, and
 * between two letters it closes what is open.
 */
function bracketsTurned<T extends Drawn>(line: readonly { readonly g: T; readonly own: boolean }[]): T[] {
  const open = new Set<number>();
  return line.map(({ g, own }, k) => {
    const kind = Math.max(OPENS.indexOf(g.ch), CLOSES.indexOf(g.ch));
    if (!own || kind < 0) return g;
    const [before, after] = [line[k - 1]?.g.ch ?? " ", line[k + 1]?.g.ch ?? " "];
    const starts = /[\s([{<\u00ab"'\u201c-]/u.test(before);
    const ends = /[\s.,;:!?)\]}>\u00bb"'\u201d\u060c\u061b\u061f-]/u.test(after);
    const opens = starts === ends ? !open.has(kind) : starts;
    if (opens) open.add(kind);
    else open.delete(kind);
    return { ...g, ch: (opens ? OPENS : CLOSES)[kind] ?? g.ch };
  });
}

/** `glyphs`, left to right, in the order they are read in a line that runs left (`left`) or right. */
export function inOrder<T extends Drawn>(glyphs: readonly T[], left: boolean): T[] {
  const cs = clustersOf(glyphs);
  if (left) {
    const kept = keptRuns(cs);
    const out: { g: T; own: boolean }[] = [];
    for (let k = cs.length - 1; k >= 0; ) {
      const run = kept.find(([from, to]) => k >= from && k < to);
      const from = run?.[0] ?? k;
      for (let j = from; j <= k; j++) for (const g of cs[j]?.glyphs ?? []) out.push({ g, own: run === undefined });
      k = from - 1;
    }
    return bracketsTurned(out);
  }
  const out: { g: T; own: boolean }[] = [];
  for (let k = 0; k < cs.length; ) {
    let end = k + 1;
    if (cs[k]?.kind === "left")
      for (let j = end; j < cs.length && cs[j]?.kind !== "right"; j++) if (cs[j]?.kind === "left") end = j + 1;
    const run = cs.slice(k, end).flatMap((c) => (c.kind === "left" ? unturned(c.glyphs) : [...c.glyphs]));
    const beside = [cs[k - 1], cs[end]].some((c) => c?.kind === "left");
    if (cs[k]?.kind === "left") out.push(...inOrder(run, true).map((g) => ({ g, own: false })));
    else out.push(...run.map((g) => ({ g, own: beside })));
    k = end;
  }
  return bracketsTurned(out);
}

/** A cluster's glyphs as they came, to be read again. */
const unturned = <T extends Drawn>(glyphs: readonly T[]): T[] => {
  const letters = glyphs.filter((g) => !MARK.test(g.ch));
  return [...(letters.length > 1 ? oneGlyph(letters) : letters), ...glyphs.filter((g) => MARK.test(g.ch))];
};
