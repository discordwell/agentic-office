// A reject beside an edit of its own line: the edit goes in the save's text batch and the reject after it in its
// review batch, so both are written when the edit leaves the rejected words as the line showed them. A line typed as
// the reject leaves it, an insertion's words out or a deletion's back at their place, is written after the reject
// instead (reject-reading.ts, plan/decided.ts). One that otherwise changes those words, or types others where a
// deletion's come back, reads two ways, so that line is refused with what to write for each.
import type { InlineToken, PendingChange, ProjectedBlock } from "@agentic-office/contracts";
import { tokensMatchText } from "@agentic-office/contracts/marks";
import type { RevisionKey } from "@agentic-office/types";
import type { Anchored, BaseView } from "./base.ts";
import type { Parts } from "./cells.ts";
import type { Refusal } from "./problems.ts";
import { placeOf, readRejects, typedAt, type RejectReading } from "./reject-reading.ts";
import { placesOf } from "./rejected-words.ts";
import type { Entry } from "./seq.ts";
import { align, textOf, tokensOfUnits, unitsOf, type Unit } from "./units.ts";

/**
 * What keeps a reject from following an edit of its line, with the line's words to write instead: the document's, or
 * null where the refusal says the ways to write it.
 */
export interface RejectTouch {
  readonly refusal: Refusal;
  readonly text: readonly InlineToken[] | "as it was" | null;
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

/** How many times these words stand in a text, none inside a longer word: "s" is not in "boats". */
function count(text: string, words: string): number {
  const inWord = (at: number): boolean => /^[\p{L}\p{N}]{2}$/u.test(text.slice(at - 1, at + 1));
  return placesOf(text, words).filter((at) => !inWord(at) && !inWord(at + words.length)).length;
}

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

type Tokens = readonly InlineToken[];

/** The paragraph of a line that holds a pending change: its words before and now, and the line with others in their place. */
export interface Holder {
  readonly pending: PendingChange;
  /** Every pending change of the paragraph. */
  readonly all: readonly PendingChange[];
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
  const allOf = (b: ProjectedBlock | undefined): readonly PendingChange[] =>
    b !== undefined && "text" in b ? b.pending : [];
  if (base?.line.kind === "block" && line.kind === "block") {
    const all = allOf(base.block);
    const pending = all.find((x) => x.key === key);
    const put = (text: Tokens): Anchored => ({ ...line, text });
    return pending === undefined ? null : { pending, all, was: base.line.text, now: line.text, put };
  }
  if (base?.line.kind !== "row" || line.kind !== "row") return null;
  for (const [k, ids] of (base.cells ?? []).entries())
    for (const [i, id] of ids.entries()) {
      const all = allOf(view.base.blocks.get(id)?.block);
      const pending = all.find((x) => x.key === key);
      if (pending === undefined) continue;
      const j = parts?.[k]?.findIndex((x) => x !== null && "anchor" in x && x.anchor === id) ?? i;
      const [was, now] = [base.line.cells[k]?.[i], line.cells[k]?.[j]];
      if (was === undefined || now === undefined) return null;
      const put = (text: Tokens): Anchored => ({
        ...line,
        cells: line.cells.map((c, x) => (x === k ? c.map((t, y) => (y === j ? text : t)) : c)),
      });
      return { pending, all, was, now, put };
    }
  return null;
}

/** Why a rejected deletion's words cannot come back in a line typed so, `r` read beside every reject of it. */
function deletionTouch(now: Tokens, p: PendingChange, r: RejectReading): RejectTouch | null {
  const n = tokensMatchText(now);
  const words = short(p.text);
  const other = p.at === undefined ? null : typedAt(r.text, n, r.place(p.at), true);
  if (words !== "" && other !== null) {
    const refusal = said(
      `The reject puts "${words}" back in this line itself, where your line has "${short(other)}": for your words alone, write accept on that ↳ line, which leaves "${words}" out; for both, type "${words}" in your line too, where it goes.`,
    );
    return { refusal, text: null };
  }
  if (words === "" || count(n, p.text) <= count(r.text, p.text)) return null;
  const refusal = said(
    `The reject puts "${words}" back in this line itself, at the place it was deleted from, and your line has it at another, so a save would write it twice: leave it out of your line and edit the rest, ${LEAVE}.`,
  );
  return { refusal, text: wordsOut(now, p.text) };
}

/**
 * Why a save cannot write an edit of a paragraph and a reject of its pending change in turn, or null when it can: the
 * edit leaves the rejected words as the line showed them, or the line is typed as the reject leaves it, when the reject
 * goes first and the edit is written on what it leaves (plan/decided.ts). `rejected`: every change the save rejects.
 */
export function rejectTouch(held: Holder, rejected: ReadonlySet<RevisionKey>): RejectTouch | null {
  const { pending: p, was, now } = held;
  const b = tokensMatchText(was);
  const n = tokensMatchText(now);
  if (b === n || KEEPS_WORDS.has(p.kind)) return null;
  const r = readRejects(b, n, held.all.filter((x) => rejected.has(x.key)), true);
  if (r.first.has(p.key)) return null;
  if (p.kind === "deletion") return deletionTouch(now, p, r);
  const from = b.indexOf(p.text);
  const puts = p.kind === "insertion" || p.kind === "move";
  if (!puts || from < 0 || p.text === "") return { refusal: OTHER, text: "as it was" };
  // Its words at its place; where that is not known, every place they stand.
  const placed = placeOf(b, p);
  const starts: number[] = placed === null ? [] : [placed];
  for (let at = from; placed === null && at >= 0; at = b.indexOf(p.text, at + 1)) starts.push(at);
  // A change over base characters x..y, or an insertion at x = y, reaches the rejected words s..e.
  const touches = (x: number, y: number): boolean =>
    starts.some((s) => (y > x ? y > s && x < s + p.text.length : x > s && x < s + p.text.length));
  const back = restored(unitsOf(was), unitsOf(now), touches);
  if (!back.touched) return null;
  const refusal = said(
    `The reject takes "${short(p.text)}" out of this line itself, and your edit changes those words: leave them as the line showed them and edit the rest, ${LEAVE}.`,
  );
  return { refusal, text: tokensOfUnits(back.units) };
}
