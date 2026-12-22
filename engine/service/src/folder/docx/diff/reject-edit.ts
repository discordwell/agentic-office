// A reject beside an edit of its own line: the edit goes in the save's text batch and the reject after it in its
// review batch, so both are written when the edit leaves the rejected words as the line showed them. An edit that
// takes every word of a rejected insertion out goes after the reject instead (plan/decided.ts). One that otherwise
// changes those words, or types a rejected deletion's words back, would write them twice, so that line is refused
// with the line to write.
import type { InlineToken, PendingChange } from "@agentic-office/contracts";
import { tokensMatchText } from "@agentic-office/contracts/marks";
import { isCounted, tokenize, wordDiff } from "../../../core/ops/diff.ts";
import type { RevisionKey } from "@agentic-office/types";
import type { Anchored, BaseView } from "./base.ts";
import type { Parts } from "./cells.ts";
import type { Refusal } from "./problems.ts";
import type { Entry } from "./seq.ts";
import { align, textOf, tokensOfUnits, unitsOf, type Unit } from "./units.ts";

/** What keeps a reject from following an edit of its line, with the line's words to write instead. */
export interface RejectTouch {
  readonly refusal: Refusal;
  readonly text: readonly InlineToken[] | null;
}

const said = (s: string): Refusal => ({
  code: "not_expressible",
  capability: "review_accept_reject",
  said: s,
});
const short = (words: string): string =>
  words.trim().length > 60 ? `${words.trim().slice(0, 60)}…` : words.trim();
const LEAVE = "or keep your edit and leave the change pending";
const OTHER = said(
  `A reject of this kind changes this line in ways a save does not read, so it cannot also edit it: put the line back as it was to reject, ${LEAVE}.`,
);

/**
 * The changes whose reject leaves the line's own words: a look's, decided before the line's edit is written
 * (plan/decided.ts), and a paragraph break's, which parts or joins the line whole.
 */
const KEEPS_WORDS: ReadonlySet<PendingChange["kind"]> = new Set([
  "format",
  "paragraph_format",
  "numbering",
  "para_mark_insertion",
  "para_mark_deletion",
]);

const count = (text: string, words: string): number =>
  words === "" ? 0 : text.split(words).length - 1;

/** The character offset in `text` of each unit, and the text's length last. */
const offsets = (units: readonly Unit[]): number[] => {
  const out = [0];
  for (const u of units) out.push((out.at(-1) ?? 0) + u.ch.length);
  return out;
};

/**
 * The agent's units with every changed stretch that `touches` (base characters from..to; an insertion at one point as
 * from = to) as the base had it, the other stretches as the agent wrote them.
 */
function restored(
  base: readonly Unit[],
  now: readonly Unit[],
  touches: (from: number, to: number) => boolean,
): { readonly units: Unit[]; readonly touched: boolean } {
  const a = align(base, now);
  const at = (k: number): number => a.base.tokens[k]?.at ?? textOf(base).length;
  const slice = (w: typeof a.base, k0: number, k1: number): readonly Unit[] =>
    w.units.slice(w.from[k0] ?? w.units.length, w.from[k1] ?? w.units.length);
  const parts: { readonly key: number; readonly units: readonly Unit[] }[] = a.pairs.map(
    ([i, j]) => ({ key: i, units: slice(a.now, j, j + 1) }),
  );
  let touched = false;
  for (const s of a.stretches) {
    const end = at(s.b1 - 1) + (a.base.tokens[s.b1 - 1]?.text.length ?? 0);
    const hit = touches(at(s.b0), s.b1 > s.b0 ? end : at(s.b0));
    touched ||= hit;
    const units = hit ? slice(a.base, s.b0, s.b1) : slice(a.now, s.n0, s.n1);
    parts.push({ key: s.b0 - 0.25, units });
  }
  return { units: parts.sort((x, y) => x.key - y.key).flatMap((p) => p.units), touched };
}

/** The agent's units with the first `words` that its base lacks taken out: what a rejected deletion puts back. */
function withoutTyped(now: readonly Unit[], words: string): Unit[] {
  const from = textOf(now).indexOf(words);
  const at = offsets(now);
  const i = at.indexOf(from);
  const j = at.indexOf(from + words.length);
  return i < 0 || j < 0 ? [...now] : [...now.slice(0, i), ...now.slice(j)];
}

/** A line's words without the first `words` in them. */
export const wordsOut = (text: readonly InlineToken[], words: string): InlineToken[] =>
  tokensOfUnits(withoutTyped(unitsOf(text), words));

/**
 * Where a pending insertion's words start in a text: at its place, where they stand there, else where they stand
 * once; null where they stand twice and its place is not known.
 */
export function placeOf(text: string, p: Pick<PendingChange, "text" | "at">): number | null {
  if (p.text === "") return null;
  if (p.at !== undefined && text.startsWith(p.text, p.at)) return p.at;
  const from = text.indexOf(p.text);
  return from < 0 || text.indexOf(p.text, from + 1) >= 0 ? null : from;
}

/** How many counted words a word diff keeps. */
const keptWords = (kept: ReturnType<typeof wordDiff>["kept"]): number =>
  kept.filter((k) => isCounted(k.docText)).length;

/**
 * What an edit of a text, `before` to `after` by the core's word diff, does to the words of a pending insertion `p`
 * in it: leaves them as the text showed them, takes every word of theirs out, or else touches them. Words of theirs it
 * keeps are taken too where it reads as well without them, the same words elsewhere in the text keeping as many.
 * null where no place of theirs is known.
 */
export function insertionFate(
  before: string,
  after: string,
  p: Pick<PendingChange, "text" | "at">,
  exact: boolean,
): "kept" | "touched" | "taken" | null {
  const from = placeOf(before, p);
  if (from === null) return null;
  const to = from + p.text.length;
  const { regions, kept } = wordDiff(before, 0, after, exact);
  const stays = new Set(kept.map((k) => k.doc));
  const theirs = tokenize(before).filter((t) => t.at >= from && t.at < to && isCounted(t.text));
  if (theirs.length > 0 && theirs.every((t) => !stays.has(t.at))) return "taken";
  const rest = `${before.slice(0, from)}${before.slice(to)}`;
  if (
    theirs.length > 0 &&
    theirs.every((t) => stays.has(t.at)) &&
    keptWords(wordDiff(rest, 0, after, exact).kept) >= keptWords(kept)
  )
    return "taken";
  const over = (r: (typeof regions)[number]): boolean =>
    r.from === r.to ? r.from > from && r.from < to : r.from < to && r.to > from;
  return regions.some(over) ? "touched" : "kept";
}

type Tokens = readonly InlineToken[];

/** The paragraph of a line that holds a pending change: its words before and now, and the line with others in their place. */
export interface Holder {
  readonly pending: PendingChange;
  readonly was: Tokens;
  readonly now: Tokens;
  readonly put: (text: Tokens) => Anchored;
}

/**
 * The paragraph of the line `e` that holds change `key`: the line's own, or, of a row, the cell paragraph `parts`
 * pairs with it. null where the line no longer has it, or the change is none of a paragraph's.
 */
export function holderOf(
  view: BaseView,
  e: Entry,
  key: RevisionKey | undefined,
  parts: Parts | undefined,
): Holder | null {
  const base = e.base;
  const line = e.line;
  const pendingOf = (b: { readonly pending?: readonly PendingChange[] } | undefined): PendingChange | undefined =>
    b?.pending?.find((x) => x.key === key);
  if (base?.line.kind === "block" && line.kind === "block") {
    const pending = pendingOf("text" in base.block ? base.block : undefined);
    const put = (text: Tokens): Anchored => ({ ...line, text });
    return pending === undefined ? null : { pending, was: base.line.text, now: line.text, put };
  }
  if (base?.line.kind !== "row" || line.kind !== "row") return null;
  for (const [k, ids] of (base.cells ?? []).entries())
    for (const [i, id] of ids.entries()) {
      const block = view.base.blocks.get(id)?.block;
      const pending = pendingOf(block !== undefined && "text" in block ? block : undefined);
      if (pending === undefined) continue;
      const j = parts?.[k]?.findIndex((x) => x !== null && "anchor" in x && x.anchor === id) ?? i;
      const [was, now] = [base.line.cells[k]?.[i], line.cells[k]?.[j]];
      if (was === undefined || now === undefined) return null;
      const put = (text: Tokens): Anchored => ({
        ...line,
        cells: line.cells.map((c, x) => (x === k ? c.map((t, y) => (y === j ? text : t)) : c)),
      });
      return { pending, was, now, put };
    }
  return null;
}

/**
 * Why a save cannot write an edit of a paragraph and a reject of its pending change `p` in turn, or null when it can: the
 * edit leaves the rejected words as the line showed them, or takes every word of theirs out, when the reject goes
 * first and the edit is written on what it leaves (plan/decided.ts).
 */
export function rejectTouch(was: Tokens, now: Tokens, p: PendingChange): RejectTouch | null {
  const b = tokensMatchText(was);
  const n = tokensMatchText(now);
  if (b === n) return null;
  if (p.kind === "insertion" && insertionFate(b, n, p, true) === "taken") return null;
  if (p.kind === "deletion") {
    if (count(n, p.text) <= count(b, p.text)) return null;
    const refusal = said(
      `The reject puts "${short(p.text)}" back in this line itself, so a save would write those words twice: leave them out of your line and edit the rest, ${LEAVE}.`,
    );
    return { refusal, text: wordsOut(now, p.text) };
  }
  if (KEEPS_WORDS.has(p.kind)) return null;
  const from = b.indexOf(p.text);
  const puts = p.kind === "insertion" || p.kind === "move";
  if (!puts || from < 0 || p.text === "") return { refusal: OTHER, text: null };
  // Its words at its place; where that is not known, every place they stand.
  const placed = placeOf(b, p);
  const starts: number[] = placed === null ? [] : [placed];
  for (let at = from; placed === null && at >= 0; at = b.indexOf(p.text, at + 1)) starts.push(at);
  // A change over base characters x..y, or an insertion at x = y, reaches the rejected words s..e.
  const touches = (x: number, y: number): boolean =>
    starts.some((s) => (y > x ? y > s && x < s + p.text.length : x > s && x < s + p.text.length));
  const r = restored(unitsOf(was), unitsOf(now), touches);
  if (!r.touched) return null;
  const refusal = said(
    `The reject takes "${short(p.text)}" out of this line itself, and your edit changes those words: leave them as the line showed them and edit the rest, ${LEAVE}.`,
  );
  return { refusal, text: tokensOfUnits(r.units) };
}
