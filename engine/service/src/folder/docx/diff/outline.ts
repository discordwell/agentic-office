// Clause numbers typed on new lines, as "- C1 Access", "  - C1.1 Keys are kept", "### C2 Hours" or a plain "1.1 Words":
// a run of new lines whose numbers form one outline (each goes on from the one before: C1, C1.1, C1.2, C2) becomes one
// multi-level numbered list, each line at its number's depth, its number taken off its words (label_dropped) and made
// the list's own: the first line starts the list in the forms typed (SetList.outline), the others join it, a heading
// keeping its style. A run whose first number goes on from the list item just above it joins that item's list, so a
// clause added later numbers itself. A plain line takes part only in a run that holds a number of two parts, and an item
// line or a heading also in two or more with a prefix ("C1", "Schedule 1"), so prose that starts with a figure stays
// prose; an item line in a run whose numbers do not go on is refused, naming the number that does, never a bullet.
import type { InlineToken } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { clauseNumber } from "../../../core/styles/typed-numbers.ts";
import { blockText, type BlockLine } from "./line.ts";
import { problem } from "./problems.ts";
import type { Entry, OutlinePlan, Seq, Sink } from "./seq.ts";

type Clause = NonNullable<ReturnType<typeof clauseNumber>>;

interface Marked {
  readonly k: number;
  readonly label: string;
  readonly clause: Clause;
  /** The line's words after the number. */
  readonly rest: InlineToken[];
}

/** A number at a text's start, before a space or a tab: a prefix, parts joined by dots, an end. */
const LEAD = /^ *((?:[A-Za-z]+(?:\. ?| )?)?[1-9][0-9]{0,2}(?:\.[1-9][0-9]{0,2}){0,8}[.)]?)(?= |$)/u;

/** The clause number a line's words start with, and the words after it; null for none. */
function leadOf(text: readonly InlineToken[]): Omit<Marked, "k"> | null {
  const [first, ...rest] = text;
  if (first?.t !== "text") return null;
  const m = LEAD.exec(first.text);
  const clause = m === null ? null : clauseNumber(m[1] ?? "");
  if (m === null || clause === null) return null;
  const after = first.text.slice(m[0].length).replace(/^ +/u, "");
  if (after === "" && rest[0]?.t !== "tab" && rest.length > 0) return null;
  const words =
    after === ""
      ? rest[0]?.t === "tab"
        ? rest.slice(1)
        : rest
      : [{ ...first, text: after }, ...rest];
  return { label: m[1] ?? "", clause, rest: words };
}

const isNew = (e: Entry | undefined): boolean =>
  e !== undefined && e.base === null && !e.refused && e.line.kind === "block";

/**
 * Whether the number `b` goes on from `a` in one outline: its next sibling (C1.2 after C1.1), its first child (C1.1
 * after C1), or the next at a shallower level (C2 after C1.3).
 */
function follows(a: Clause, b: Clause): boolean {
  if (a.prefix !== b.prefix) return false;
  const [p, q] = [a.parts, b.parts];
  const same = (n: number): boolean => q.slice(0, n).every((x, i) => x === p[i]);
  if (q.length === p.length + 1) return same(p.length) && q.at(-1) === 1;
  if (q.length > p.length) return false;
  return same(q.length - 1) && q.at(-1) === (p[q.length - 1] ?? 0) + 1;
}

/** The number that goes on from `a` at depth `depth`, as the agent would type it. */
function nextOf(a: Clause, depth: number): string {
  const parts = depth > a.parts.length ? [...a.parts, 1] : a.parts.slice(0, depth);
  if (depth <= a.parts.length) parts[depth - 1] = (parts[depth - 1] ?? 0) + 1;
  return `${a.prefix}${parts.join(".")}${a.end}`;
}

/** The list item just above the run, with its number, when its list's label reads as a clause number. */
function itemAbove(
  seq: Seq,
  from: number,
): { readonly anchor: AnchorId; readonly clause: Clause } | null {
  const b = seq.entries[from - 1]?.base?.block;
  const label =
    b !== undefined && "list" in b && b.inCell === null ? (b.list?.label ?? null) : null;
  const clause = label === null ? null : clauseNumber(label);
  return b === undefined || clause === null ? null : { anchor: b.anchor, clause };
}

/** Why a line's number does not go on, and the number to write. */
function notOn(m: Marked, prev: Clause | null): string {
  if (prev === null)
    return `${m.label} starts a new list below its first level: write the line of its first level, ${m.clause.prefix}${m.clause.parts[0] ?? 1}${m.clause.end} and its words, above it.`;
  return `${m.label} does not follow the number before it: a new list numbers its lines in order, so write ${nextOf(prev, m.clause.parts.length)} here.`;
}

/**
 * The lines of one prefix in a run, in order, that the outline may number: all of them where one number has two parts,
 * else the item lines and headings where they have a prefix ("C1", "Schedule 1"); two or more, but for one item line
 * or heading that goes on from the list item above (`joins`) or is a prefixed clause of two parts ("C1.1"). A bare
 * "1.5 kg" alone, or a "Q1" alone, is words.
 */
function takers(seq: Seq, group: readonly Marked[], joins: boolean): Marked[] {
  const multi = group.some((m) => m.clause.parts.length > 1);
  const prefixed = (group[0]?.clause.prefix ?? "") !== "";
  const plain = (m: Marked): boolean => (seq.entries[m.k]?.line as BlockLine).marker === null;
  const take = group.filter((m) => (plain(m) ? multi : multi || prefixed));
  const one = take.some((m) => !plain(m)) && (joins || (prefixed && multi));
  return take.length < (one ? 1 : 2) ? [] : take;
}

/** Each line of `take` made a line of one outline, or the refusal of the first whose number does not go on. */
function outline(seq: Seq, take: readonly Marked[], from: number, out: Sink): void {
  const above = itemAbove(seq, from);
  const first = take[0];
  if (first === undefined) return;
  const joins = above !== null && follows(above.clause, first.clause);
  let prev: Clause | null = joins ? above.clause : null;
  for (const m of take) {
    const ok = prev === null ? m.clause.parts.length === 1 : follows(prev, m.clause);
    if (!ok) {
      const e = seq.entries[m.k] as Entry;
      const line = e.line as BlockLine;
      // Plain lines and headings that do not go on stay as typed, and so do bare figures of two parts with no first
      // level ("1.5 kg"); an item line of a clause outline would fall back to a bullet.
      const items = take.some((x) => (seq.entries[x.k]?.line as BlockLine).marker?.m === "item");
      const clauses = first.clause.prefix !== "" || take.some((x) => x.clause.parts.length === 1);
      if (!items || !clauses) return;
      const refusal = { code: "not_expressible" as const, capability: null, said: notOn(m, prev) };
      out.problems.push(problem(refusal, line.at, blockText(null, line), null));
      e.refused = true;
      return;
    }
    prev = m.clause;
  }
  // The first number typed at each level, from the first: the forms the new list numbers in.
  const forms: string[] = [];
  for (const m of take) forms[m.clause.parts.length - 1] ??= m.label;
  for (const m of take) {
    const e = seq.entries[m.k] as Entry;
    const line = e.line as BlockLine;
    const level = m.clause.parts.length;
    const plan: OutlinePlan =
      above !== null && joins
        ? { join: above.anchor }
        : m === first
          ? { start: "number", outline: forms }
          : { after: first.k };
    e.line = {
      ...line,
      marker: line.marker?.m === "heading" ? line.marker : { m: "item", level },
      text: m.rest,
    };
    e.kind = "number";
    e.outline = { plan, level };
    out.notes.push({ note: "label_dropped", at: line.at });
  }
}

/** A line an outline took, as the save read it: its number off its words, an item of its number's depth. */
export function outlined(line: BlockLine): BlockLine {
  const lead = leadOf(line.text);
  if (lead === null) return line;
  const level = lead.clause.parts.length;
  const marker = line.marker?.m === "heading" ? line.marker : { m: "item" as const, level };
  return { ...line, marker, label: null, text: lead.rest };
}

/**
 * Each run of new body lines read for clause numbers, before readLists reads typed numbers (lists.ts): the lines an
 * outline takes carry its plan (`Entry.outline`), which listPlan follows (like.ts), and are kept by "file:line" in
 * `taken`, which the read-back reads as outlined() does.
 */
export function readOutlines(seq: Seq, taken: Set<string>, out: Sink): void {
  if (seq.group !== "body") return;
  let k = 0;
  while (k < seq.entries.length) {
    if (!isNew(seq.entries[k])) {
      k++;
      continue;
    }
    const from = k;
    const marked: Marked[] = [];
    for (; isNew(seq.entries[k]); k++) {
      const lead = leadOf((seq.entries[k]?.line as BlockLine).text);
      if (lead !== null) marked.push({ k, ...lead });
    }
    // Lines of one prefix in a row are one outline; another prefix starts the next.
    const groups: Marked[][] = [];
    for (const m of marked)
      if (groups.at(-1)?.[0]?.clause.prefix === m.clause.prefix) groups.at(-1)?.push(m);
      else groups.push([m]);
    groups.forEach((g, i) => {
      const at = i === 0 ? from : (g[0]?.k ?? from);
      const above = itemAbove(seq, at);
      const first = g[0]?.clause;
      const take = takers(
        seq,
        g,
        above !== null && first !== undefined && follows(above.clause, first),
      );
      outline(seq, take, at, out);
      for (const m of take) {
        const e = seq.entries[m.k];
        if (e?.outline !== undefined) taken.add(`${e.line.at.file}:${e.line.at.line}`);
      }
    });
  }
}
