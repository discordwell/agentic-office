// A line's text as units the word diff can pair: one per character, atom, ⇥ or ↵, each with its marks and link.
// Their match text is v1's, so tokenize and wordDiff read it as the core reads the block, and the pairs they give
// say which words the agent kept, which it changed, and how each kept word's marks moved.
import type { AtomKind, InlineToken, Mark, RunLook } from "@agentic-office/contracts";
import type { Fit } from "../../../core/ops/added-fit.ts";
import { keptOutOf } from "../../../core/ops/comment-edges.ts";
import { tokenize, wordDiff, type Token } from "../../../core/ops/diff.ts";
import { faceKey, MARK_ORDER } from "@agentic-office/contracts/marks";

export interface Unit {
  /** The unit's match text: a character, the atom's whole token, "⇥" or "↵". */
  readonly ch: string;
  readonly marks: readonly Mark[];
  readonly link: string | null;
  readonly atom: AtomKind | null;
  readonly kind: "text" | "tab" | "break" | "atom";
  /** A text's or a tab's hand-set face, its style's taken off (diff/faces.ts). */
  readonly look?: RunLook;
}

export function unitsOf(tokens: readonly InlineToken[], link: string | null = null): Unit[] {
  return tokens.flatMap((t): Unit[] => {
    if (t.t === "text") {
      const look = t.look === undefined ? {} : { look: t.look };
      return Array.from(t.text, (ch) => ({
        ch,
        marks: t.marks,
        link,
        atom: null,
        kind: "text" as const,
        ...look,
      }));
    }
    if (t.t === "link") return unitsOf(t.children, t.target);
    if (t.t === "atom") {
      const look = t.look === undefined ? {} : { look: t.look };
      return [{ ch: t.token, marks: [], link, atom: t.atom, kind: "atom", ...look }];
    }
    if (t.t === "tab")
      return [
        {
          ch: "⇥",
          marks: t.marks ?? [],
          link,
          atom: null,
          kind: "tab",
          ...(t.look === undefined ? {} : { look: t.look }),
        },
      ];
    return [{ ch: "↵", marks: [], link, atom: null, kind: "break" }];
  });
}

/** Whether two texts are the same in every word, object, mark, look and link. */
export const sameText = (a: readonly InlineToken[], b: readonly InlineToken[]): boolean =>
  a === b || JSON.stringify(a) === JSON.stringify(b);

export const textOf = (units: readonly Unit[]): string => units.map((u) => u.ch).join("");

export const sameMarks = (a: readonly Mark[], b: readonly Mark[]): boolean =>
  a.length === b.length && a.every((m) => b.includes(m));

/** Whether two units show the same marks and hand-set face. */
export const sameLook = (a: Unit, b: Unit): boolean =>
  sameMarks(a.marks, b.marks) && faceKey(a.look) === faceKey(b.look);

export const isWhite = (u: Unit | undefined): boolean => u?.kind === "text" && /^\s$/u.test(u.ch);

function pushText(out: InlineToken[], ch: string, marks: readonly Mark[], look?: RunLook): void {
  const last = out.at(-1);
  if (last?.t === "text" && sameMarks(last.marks, marks) && faceKey(last.look) === faceKey(look))
    out[out.length - 1] = { ...last, text: last.text + ch };
  else
    out.push({
      t: "text",
      text: ch,
      marks: MARK_ORDER.filter((m) => marks.includes(m)),
      ...(look === undefined ? {} : { look }),
    });
}

function plainTokens(units: readonly Unit[]): InlineToken[] {
  const out: InlineToken[] = [];
  for (const u of units) {
    if (u.kind === "text") pushText(out, u.ch, u.marks, u.look);
    else if (u.kind === "tab")
      out.push({
        t: "tab",
        ...(u.look === undefined ? {} : { look: u.look }),
        ...(u.marks.length === 0 ? {} : { marks: u.marks }),
      });
    else if (u.kind === "break") out.push({ t: "line_break" });
    else out.push({ t: "atom", atom: u.atom ?? "control", token: u.ch });
  }
  return out;
}

/** Units back as tokens: a run of one link's units is one link token. */
export function tokensOfUnits(units: readonly Unit[]): InlineToken[] {
  const out: InlineToken[] = [];
  let i = 0;
  while (i < units.length) {
    const link = units[i]?.link ?? null;
    let j = i;
    while (j < units.length && (units[j]?.link ?? null) === link) j++;
    const run = plainTokens(units.slice(i, j));
    if (link === null) out.push(...run);
    else out.push({ t: "link", target: link, children: run });
    i = j;
  }
  return out;
}

/** The units of each word of a text: token k covers units from[k] up to from[k + 1]. */
export interface Words {
  readonly units: readonly Unit[];
  readonly tokens: readonly Token[];
  readonly from: readonly number[];
}

/** `cuts`: offsets at which a word ends, though the text goes on without a space. */
export function wordsOf(units: readonly Unit[], cuts: readonly number[] = []): Words {
  const starts = new Map<number, number>();
  let at = 0;
  units.forEach((u, i) => {
    starts.set(at, i);
    at += u.ch.length;
  });
  const text = textOf(units);
  const ends = [...new Set([0, ...cuts, text.length])].sort((a, b) => a - b);
  const tokens = ends.slice(1).flatMap((end, k) => tokenize(text.slice(ends[k], end)).map((t) => ({ ...t, at: t.at + (ends[k] ?? 0) })));
  const from = [...tokens.map((t) => starts.get(t.at) ?? units.length), units.length];
  return { units, tokens, from };
}

export const unitsOfWord = (w: Words, k: number): readonly Unit[] =>
  w.units.slice(w.from[k] ?? 0, w.from[k + 1] ?? w.units.length);

/** A changed stretch: base words b0..b1 gave way to the agent's words n0..n1. */
export interface Stretch {
  readonly b0: number;
  readonly b1: number;
  readonly n0: number;
  readonly n1: number;
  /** New words whose place the looks beside them tell, not the text alone (looksFit). */
  readonly slid?: true;
}
export interface Alignment {
  readonly base: Words;
  readonly now: Words;
  /** Words kept, as (base word, agent's word). */
  readonly pairs: readonly (readonly [number, number])[];
  readonly stretches: readonly Stretch[];
}

/** The nearest word's unit from i on by `step`, past spaces; undefined where an object or a break comes first. */
export function wordFrom(units: readonly Unit[], i: number, step: 1 | -1): Unit | undefined {
  let k = i;
  while (isWhite(units[k])) k += step;
  return units[k]?.kind === "text" ? units[k] : undefined;
}

/**
 * How two texts' looks fit a pairing of their words (core/ops/added-fit.ts): a word kept looks as it did, and new words
 * between two looks stand right beside the words that look as they do. A line shows a space at the edge of bold words
 * as plain, so the words tell it, not the space. A link's edge is links.ts's to settle, so it tells nothing here.
 */
function looksFit(b: Words, n: Words): Fit {
  const placeIn = (w: Words): ((t: Token | undefined) => number) => {
    const at = new Map(w.tokens.map((t, k) => [t.at, w.from[k] ?? 0]));
    return (t) => (t === undefined ? w.units.length : (at.get(t.at) ?? 0));
  };
  const [was, is] = [placeIn(b), placeIn(n)];
  return {
    unlike: (doc, given) => {
      const [x, y] = [b.units[was(doc)], n.units[is(given)]];
      return x !== undefined && y !== undefined && x.link === y.link && !sameLook(x, y);
    },
    apart: (next, first) => {
      const p = was(next);
      const [left, right] = [wordFrom(b.units, p - 1, -1), wordFrom(b.units, p, 1)];
      const word = wordFrom(n.units, is(first), 1);
      if (left === undefined || right === undefined || word === undefined) return false;
      if (left.link !== right.link || sameLook(left, right)) return false;
      if (sameLook(word, left)) return isWhite(b.units[p - 1]);
      return sameLook(word, right) && isWhite(b.units[p]);
    },
  };
}

/**
 * v1's word diff over the two texts, folded, with its regions read back as which words it paired. `looks`: where the
 * text alone leaves open which of like words are new, the looks tell.
 */
export function align(base: readonly Unit[], now: readonly Unit[], looks = false): Alignment {
  let b = wordsOf(base);
  let n = wordsOf(now);
  const fit = looks ? looksFit(b, n) : null;
  const text = textOf(base);
  const linked = base.flatMap((u, k) => (k > 0 && base[k - 1]?.link !== u.link ? [base.slice(0, k).reduce((at, x) => at + x.ch.length, 0)] : []));
  const whole = wordDiff(text, 0, textOf(now), false, null, fit).regions;
  const regions = keptOutOf(whole, text, { comments: [], links: linked });
  // A change that stops at a link's edge stops there in the new text too, "icon." before "icon.net" for one word.
  if (regions.some((r, k) => r !== whole[k])) {
    b = wordsOf(base, regions.flatMap((r) => [r.from, r.to]));
    n = wordsOf(now, regions.flatMap((r) => [r.at ?? 0, (r.at ?? 0) + r.text.length]));
  }
  const pairs: [number, number][] = [];
  const stretches: Stretch[] = [];
  let i = 0;
  let j = 0;
  for (const r of regions) {
    while (i < b.tokens.length && (b.tokens[i]?.at ?? 0) < r.from) pairs.push([i++, j++]);
    const [b0, n0] = [i, j];
    while (i < b.tokens.length && (b.tokens[i]?.at ?? 0) < r.to) i++;
    let taken = 0;
    while (taken < r.text.length && j < n.tokens.length) taken += n.tokens[j++]?.text.length ?? 1;
    stretches.push({ b0, b1: i, n0, n1: j, ...(r.slid === undefined ? {} : { slid: r.slid }) });
  }
  while (i < b.tokens.length && j < n.tokens.length) pairs.push([i++, j++]);
  return { base: b, now: n, pairs, stretches };
}
