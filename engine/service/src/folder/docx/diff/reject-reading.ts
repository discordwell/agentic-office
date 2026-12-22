// How a line reads beside rejects of its pending changes. The line may stand as the document showed it, for the reject
// to change, or be typed already as the reject leaves it: a deletion's words back at their place, an insertion's gone.
// Each change is read by itself, the way that leaves the fewest words of the line's edit; one read as typed already is
// decided before the edit, which is then written on the text it leaves (plan/decided.ts).
import type { PendingChange } from "@agentic-office/contracts";
import type { RevisionKey } from "@agentic-office/types";
import { isCounted, tokenize, wordDiff } from "../../../core/ops/diff.ts";

type Placed = Pick<PendingChange, "text" | "at">;

/**
 * Where a pending insertion's words start in a text: at its place, where they stand there, else where they stand
 * once; null where they stand twice and its place is not known.
 */
export function placeOf(text: string, p: Placed): number | null {
  if (p.text === "") return null;
  if (p.at !== undefined && text.startsWith(p.text, p.at)) return p.at;
  const from = text.indexOf(p.text);
  return from < 0 || text.indexOf(p.text, from + 1) >= 0 ? null : from;
}

/** How many counted words a word diff keeps. */
const keptWords = (text: string, after: string, exact: boolean): number =>
  wordDiff(text, 0, after, exact).kept.filter((k) => isCounted(k.docText)).length;

/** Whether two texts share more than half of the counted words of each. */
export function alike(a: string, b: string): boolean {
  const counted = (s: string): number => tokenize(s).filter((t) => isCounted(t.text)).length;
  return keptWords(a, b, true) * 2 > Math.max(counted(a), counted(b));
}

/**
 * What an edit of a text, `before` to `after` by the core's word diff, does to the words of a pending insertion `p`
 * in it: leaves them as the text showed them, takes every word of theirs out, or else touches them. Words of theirs it
 * keeps are taken too where it reads as well without them, the same words elsewhere in the text keeping as many.
 * null where no place of theirs is known.
 */
export function insertionFate(
  before: string,
  after: string,
  p: Placed,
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
  if (theirs.length > 0 && keptWords(rest, after, exact) >= keptWords(before, after, exact)) return "taken";
  const over = (r: (typeof regions)[number]): boolean =>
    r.from === r.to ? r.from > from && r.from < to : r.from < to && r.to > from;
  return regions.some(over) ? "touched" : "kept";
}

/** What rejected changes leave of a text. */
export interface Left {
  readonly text: string;
  /** Where the place `at` of the text before them is after them; `past`: behind the deleted words back there. */
  readonly place: (at: number, past?: boolean) => number;
}

/** A text as the rejects of `ps` leave it: each insertion's words out, each deletion's back at their place. */
export function leftBy(text: string, ps: readonly PendingChange[]): Left {
  const edits = ps.flatMap((p) => {
    if (p.kind === "deletion") return p.at === undefined ? [] : [{ at: p.at, to: p.at, put: p.text }];
    const at = placeOf(text, p) ?? text.indexOf(p.text);
    return at < 0 ? [] : [{ at, to: at + p.text.length, put: "" }];
  });
  // Deleted words stood before the new ones at their place; those inside new words that go, go too.
  edits.sort((x, y) => x.at - y.at || x.to - y.to);
  let out = "";
  let from = 0;
  for (const e of edits) {
    out += text.slice(from, Math.max(from, e.at)) + (e.at < from ? "" : e.put);
    from = Math.max(from, e.to);
  }
  const place = (at: number, past = false): number =>
    edits.reduce(
      (n, e) => (e.at < at || (past && e.at === at) ? n + e.put.length - (Math.min(e.to, at) - e.at) : n),
      at,
    );
  return { text: out + text.slice(from), place };
}

/** Stands between words no space parts, as a deleted "April" and the "May" typed over it, so that each is a word. */
const PARTED = "\uE000";
const parted = (text: string, from: number, to: number): string =>
  `${text.slice(0, from)}${PARTED}${text.slice(from, to)}${PARTED}${text.slice(to)}`;

/** How many words and signs of the two texts the word diff does not keep. */
function changed(text: string, after: string, exact: boolean): number {
  const isSign = (s: string): boolean => s.trim() !== "" && s !== PARTED;
  const signs = (s: string): number => tokenize(s).filter((t) => isSign(t.text)).length;
  const kept = wordDiff(text, 0, after, exact).kept.filter((k) => isSign(k.docText)).length;
  return signs(text) + signs(after) - 2 * kept;
}

/** How a line's text reads beside the rejects of its changes. */
export interface RejectReading extends Left {
  /** The changes the line is typed without, as their rejects leave it: `text` is the line's before its own edit. */
  readonly first: ReadonlySet<RevisionKey>;
}

/** Two rounds settle a change whose words another's hold too; the rounds end in any case. */
const ROUNDS = 4;

/** The line's text, `before` to `after`, beside the rejects of `rejected`, pending changes of its paragraph. */
export function readRejects(
  before: string,
  after: string,
  rejected: readonly PendingChange[],
  exact: boolean,
): RejectReading {
  const placed = rejected.filter(
    (p) =>
      p.text.trim() !== "" &&
      p.carried !== true &&
      (p.kind === "deletion" ? p.at !== undefined : p.kind === "insertion" && placeOf(before, p) !== null),
  );
  const first = new Set(placed.map((p) => p.key));
  const leaves = (p: PendingChange, also: boolean): Left =>
    leftBy(before, placed.filter((x) => (x === p ? also : first.has(x.key))));
  const typedSo = (p: PendingChange): boolean => {
    const [by, without] = [leaves(p, true).text, leaves(p, false)];
    const { text } = p;
    if (p.kind === "deletion") {
      const at = without.place(p.at ?? 0);
      const least = Math.min(...[by, parted(by, at, at + text.length)].map((t) => changed(t, after, exact)));
      return least < changed(without.text, after, exact);
    }
    const at = without.place(placeOf(before, p) ?? 0, true);
    const fate = insertionFate(without.text, after, { text, at }, exact);
    const alone = parted(without.text, at, at + text.length);
    return (
      fate === "taken" ||
      (fate === "touched" && insertionFate(alone, after, { text, at: at + 1 }, exact) === "taken")
    );
  };
  for (let k = 0, settled = false; !settled && k < ROUNDS; k++) {
    settled = true;
    for (const p of placed) {
      const so = typedSo(p);
      if (so === first.has(p.key)) continue;
      settled = false;
      if (so) first.add(p.key);
      else first.delete(p.key);
    }
  }
  return { first, ...leftBy(before, placed.filter((p) => first.has(p.key))) };
}

/**
 * The new words an edit types where the words of a rejected deletion come back, `at` in the text: those may stand for
 * them or beside them. null where it types none there.
 */
export function typedAt(text: string, after: string, at: number, exact: boolean): string | null {
  const none = (from: number, to: number): boolean =>
    text.slice(Math.min(from, to), Math.max(from, to)).trim() === "";
  const there = wordDiff(text, 0, after, exact).regions.find((r) =>
    r.from === r.to ? none(r.from, at) : r.from < at && r.to > at && !none(r.from, at) && !none(at, r.to),
  );
  return there === undefined || there.text.trim() === "" ? null : there.text.trim();
}
