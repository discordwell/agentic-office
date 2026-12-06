// A reject beside an edit of its own line: the edit goes in the save's text batch and the reject after it in its
// review batch, so both are written when the edit leaves the rejected words as the line showed them. An edit that
// changes those words, or types a rejected deletion's words back, would write them twice, so that line is refused with
// the line to write.
import type { InlineToken, PendingChange } from "@agentic-office/contracts";
import { tokensMatchText } from "@agentic-office/contracts/marks";
import type { Anchored } from "./base.ts";
import type { Refusal } from "./problems.ts";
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

/**
 * Why a save cannot write an edit of a line and a reject of its pending change `p` in turn, or null when it can: the
 * edit leaves the rejected words as the line showed them.
 */
export function rejectTouch(base: Anchored, now: Anchored, p: PendingChange): RejectTouch | null {
  if (base.kind !== "block" || now.kind !== "block") return { refusal: OTHER, text: null };
  const b = tokensMatchText(base.text);
  const n = tokensMatchText(now.text);
  if (b === n) return null;
  if (p.kind === "deletion") {
    if (count(n, p.text) <= count(b, p.text)) return null;
    const refusal = said(
      `The reject puts "${short(p.text)}" back in this line itself, so a save would write those words twice: leave them out of your line and edit the rest, ${LEAVE}.`,
    );
    return { refusal, text: tokensOfUnits(withoutTyped(unitsOf(now.text), p.text)) };
  }
  const from = b.indexOf(p.text);
  if (p.kind !== "insertion" || from < 0 || p.text === "") return { refusal: OTHER, text: null };
  const starts: number[] = [];
  for (let at = from; at >= 0; at = b.indexOf(p.text, at + 1)) starts.push(at);
  // A change over base characters x..y, or an insertion at x = y, reaches the rejected words s..e.
  const touches = (x: number, y: number): boolean =>
    starts.some((s) => (y > x ? y > s && x < s + p.text.length : x > s && x < s + p.text.length));
  const r = restored(unitsOf(base.text), unitsOf(now.text), touches);
  if (!r.touched) return null;
  const refusal = said(
    `The reject takes "${short(p.text)}" out of this line itself, and your edit changes those words: leave them as the line showed them and edit the rest, ${LEAVE}.`,
  );
  return { refusal, text: tokensOfUnits(r.units) };
}
