// The rows that run beside a row (place-row.ts): other pieces of its parent at its step, a mark, a number, a heading or
// a line for each of its pieces. A new piece of the row gains one of each: with the words the op gives that row; the
// next number after marks that count, 1, 2, 3, which stay where they are; else a copy of the one beside the piece it
// stands after. A row that has words of its own for every piece and is given none for the new one refuses the op, as
// the new piece would stand there with another's words or with none.
import type { RefusalReason } from "@agentic-office/contracts";
import { forward } from "./frame.ts";
import type { Item } from "./place.ts";
import { uncopiable, type NewText } from "./row-copy.ts";
import { across, lead, near, slotsOf, type Axis, type Slots, type Stand } from "./row-slots.ts";

/** Another row of the parent at the row's step, in order. */
export interface Beside {
  readonly order: readonly Stand[];
  readonly slots: Slots;
  /** Each copy's words, in order; null: those of the piece it is a copy of. */
  readonly texts: readonly (readonly NewText[])[] | null;
}
/** The words given for one such row, each after a piece of it. */
export interface Given {
  readonly after: readonly string[];
  readonly texts: readonly (readonly NewText[])[];
}
export interface Main {
  readonly axis: Axis;
  readonly step: number;
  readonly count: number;
  readonly slots: Slots;
}
const COUNTED = /^(\D*)(\d+)(\D*)$/u;

const wordsOf = (o: Stand): string =>
  (o.i.u.piece.text?.paragraphs ?? [])
    .map((p) => p.runs.map((r) => (r.kind === "text" ? r.text : "")).join(""))
    .join(" / ");

/** The pieces in order along the axis, each with its start. */
export const ordered = (a: Axis, items: readonly Item[]): Stand[] =>
  items.map((i) => ({ i, at: lead(a, forward(i.placed)) })).sort((p, q) => p.at - q.at);

/** The words of the `n` marks after marks that count up by one, or null where they do not. */
function countedOn(order: readonly Stand[], n: number): NewText[][] | null {
  const read = order.map((o) => COUNTED.exec(wordsOf(o)));
  const [, before = "", first = "", after = ""] = read[0] ?? [];
  const from = Number(first);
  if (first === "" || !Number.isSafeInteger(from)) return null;
  const said = (k: number): string => `${before}${String(from + k).padStart(first.length, "0")}${after}`;
  if (!read.every((m, k) => m?.[0] === said(k))) return null;
  return Array.from({ length: n }, (_, k) => [{ text: said(order.length + k), marks: [], links: [] }]);
}

/** Two pieces of one such row: one kind, size and line, one past the other. */
function alike(a: Axis, p: Item, q: Item): boolean {
  const [b, c] = [forward(p.placed), forward(q.placed)];
  const same = p.u.piece.kind === q.u.piece.kind && near(b.w, c.w) && near(b.h, c.h);
  return same && near(across(a, b), across(a, c)) && !near(lead(a, b), lead(a, c));
}

const unwritten = (order: readonly Stand[]): string =>
  order.map((o) => `{${o.i.u.anchor}} "${wordsOf(o)}"`).join(", ");

type Read = Beside | { readonly why: string } | null;
/** A set as a row at the main row's step; null: it is none, or has none for each piece. */
function besideOf(set: readonly Item[], main: Main, given: readonly Given[]): Read {
  const order = ordered(main.axis, set);
  const even = order.every((o, k) => k === 0 || near(o.at - (order[k - 1]?.at ?? 0), main.step));
  if (!even || order.length < Math.max(2, main.count - 1)) return null;
  if (order.some((o) => uncopiable(o.i.u.piece) !== null)) return null;
  const mine = given.find((g) => order.some((o) => o.i.u.anchor === g.after[0]));
  if (mine !== undefined) {
    const before = mine.after.map((a) => order.findIndex((o) => o.i.u.anchor === a) + 1);
    return { order, slots: slotsOf(order, main.step, before), texts: mine.texts };
  }
  const n = main.slots.holes.length;
  const next = countedOn(order, n);
  if (next !== null) return { order, slots: slotsOf(order, main.step, next.map(() => order.length)), texts: next };
  if (new Set(order.map(wordsOf)).size > 1)
    return order.length < main.count ? null : { why: unwritten(order) };
  const whole = order.every((o) => (o.i.u.piece.text?.paragraphs.length ?? 0) <= 1);
  return whole ? { order, slots: main.slots, texts: null } : null;
}

/** The rows beside `main` among `others`, or the refusal of one that is given no words, or of words no row takes. */
export function besides(
  others: readonly Item[],
  main: Main,
  given: readonly Given[],
  index: number,
): Beside[] | RefusalReason {
  const sets: Item[][] = [];
  for (const i of others) {
    const set = sets.find((s) => s.every((x) => alike(main.axis, x, i)));
    if (set === undefined) sets.push([i]);
    else set.push(i);
  }
  const no = (path: string, problem: string, expected: string): RefusalReason => ({
    code: "invalid_input",
    issues: [{ path: `ops[${index}].row.${path}`, problem, expected, didYouMean: null }],
  });
  const read = sets.flatMap((s) => besideOf(s, main, given) ?? []);
  const out = read.flatMap((x) => ("why" in x ? [] : [x]));
  const bare = read.flatMap((x) => ("why" in x ? [x.why] : []))[0];
  if (bare !== undefined)
    return no(
      "add",
      `each piece of the row has words in a piece of its own beside it, ${bare}, and the new one is given none`,
      "the new one's words there too, on a new line under the line of the one they stand after",
    );
  const lost = given.find((g) => !out.some((x) => x.texts === g.texts));
  if (lost !== undefined)
    return no("beside", `{${lost.after[0] ?? ""}} stands in no row at the row's step`, "pieces that stand one beside each piece of the row");
  return out;
}

