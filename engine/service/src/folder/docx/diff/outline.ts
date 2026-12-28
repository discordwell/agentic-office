// Clause numbers typed on new lines, as "- C1 Access", "  - C1.1 Keys are kept", "### C2 Hours" or a plain "1.1 Words".
// Each such line goes on from the nearest numbered line above it whose number is a clause number, others passed over:
// a heading or item the document has, a line its run already took, or a new heading of its run that copies a numbered
// heading, whose number only the save gives. It joins that line's list at that line's level plus the parts it adds
// (C1.1 under a heading numbered C1 at level 2 goes at level 3), its number taken off its words (label_dropped) and
// made the list's own; a level the list lacks is made in the typed form (core styles/levels.ts), and the read-back
// refuses a line whose number the saved file gives otherwise (session/readback.ts). With no such line, a run's lines
// whose numbers go on from each other become one new multi-level list in the forms typed (SetList.outline). A plain
// line takes part only in a run that holds a number of two parts, and an item line or a heading also in two or more
// with a prefix ("C1", "Schedule 1"), so prose that starts with a figure stays prose, as does a line whose number
// follows a word no label is made of ("On 4 May") or says itself to be words ("- Section 4 covers", outline-words.ts);
// an item line whose number does not go on is refused, naming the number that does, never a bullet. A line tagged [Heading 2] numbers its section by hand: its number stays its words.
import type { InlineToken } from "@agentic-office/contracts";
import { clauseNumber } from "../../../core/styles/typed-numbers.ts";
import { headingTagged } from "./lists.ts";
import { blockText, type BlockLine } from "./line.ts";
import {
  clauseOf,
  follows,
  nearest,
  type Clause,
  type Marked,
  type Numbered,
} from "./outline-above.ts";
import { numbersOf } from "./outline-words.ts";
import { problem } from "./problems.ts";
import type { Entry, OutlinePlan, Seq, Sink } from "./seq.ts";

/** A line's plan and list level from 0, or why its number does not go on; null where it starts a new list. */
type Placed = { readonly plan: OutlinePlan; readonly level: number } | { readonly said: string };

/** The outlines read so far: each taken line by its entry, and the lines that read as "file:line" with their number. */
export type Outlined = Map<string, { readonly level: number; readonly label: string }>;

/** A number at a text's start, before a space or a tab: a prefix, parts joined by dots, an end. */
const LEAD = /^ *((?:[A-Za-z]+(?:\. ?| )?)?[1-9][0-9]{0,2}(?:\.[1-9][0-9]{0,2}){0,8}[.)]?)(?= |$)/u;

/** The words, and their short forms, that documents number their parts by: "Schedule 1", "Art. 5", "Step 2". */
const PART_WORDS = new Set(
  (
    "Article Art Section Sec Clause Cl Schedule Sch Part Pt Chapter Ch Appendix Annex Exhibit Attachment " +
    "Paragraph Regulation Reg Recital Rule Step Stage Phase Item Question Task Lesson Unit Module"
  ).split(" "),
);

/**
 * Whether a typed number's prefix is a label's: none, letters on the number ("C1"), one letter and a dot ("A.1"), a
 * word documents number their parts by, or a prefix the document's own lists use. Any other word and a space before
 * a number starts a sentence ("On 4 May"), whose words stay its own.
 */
function labelPrefix(prefix: string, own: ReadonlySet<string>): boolean {
  const word = /^([A-Za-z]+)(\. ?| )$/u.exec(prefix);
  if (word === null || own.has(prefix)) return true;
  const [, letters = "", sign = ""] = word;
  return (letters.length === 1 && sign.startsWith(".")) || PART_WORDS.has(letters);
}

/** The clause number a line's words start with, and the words after it; null for none, or one typed as words. */
export function leadOf(text: readonly InlineToken[]): Omit<Marked, "k"> | null {
  const [first, ...rest] = text;
  if (first?.t !== "text" || first.signs === true) return null;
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

/** The number that goes on from `a` at depth `depth`, as the agent would type it. */
function nextOf(a: Clause, depth: number): string {
  const parts = depth > a.parts.length ? [...a.parts, 1] : a.parts.slice(0, depth);
  if (depth <= a.parts.length) parts[depth - 1] = (parts[depth - 1] ?? 0) + 1;
  return `${a.prefix}${parts.join(".")}${a.end}`;
}

/** The first number under a new heading whose numbers have `parts` parts, as `m` would type it: one part more, 1. */
const firstUnder = (m: Marked, parts: number): string =>
  `${m.clause.prefix}${[...Array<number>(parts).keys()].map((i) => m.clause.parts[i] ?? 1).join(".")}.1${m.clause.end}`;

/** Where marked line `m` goes under the numbered line `p`, or why it cannot; null where it starts a new list. */
function placed(m: Marked, p: Numbered | null): Placed | null {
  const parts = m.clause.parts.length;
  if (p === null) return null;
  const plan = p.starts === undefined ? p.plan : { after: p.starts };
  // A new heading's number is the save's: a number one part deeper, with a prefix where the copied heading's has one,
  // goes under it, and any other starts a list of its own.
  if (p.clause === null) {
    if (parts !== p.parts + 1 || (p.prefix === "") !== (m.clause.prefix === "")) return null;
    return m.clause.parts.at(-1) === 1
      ? { plan, level: p.level + 1 }
      : {
          said: `${m.label} is the first clause under the new heading above it, so its number has one part more than the heading's and ends in 1: write ${firstUnder(m, p.parts)} here.`,
        };
  }
  if (p.clause.prefix !== m.clause.prefix) return null;
  const level = p.level + parts - p.parts;
  if (!follows(p.clause, m.clause) || level < 0 || level > 8)
    return {
      said: `${m.label} does not follow ${p.clause.prefix}${p.clause.parts.join(".")}${p.clause.end} above it: write ${nextOf(p.clause, parts)} here.`,
    };
  return { plan, level };
}

/**
 * Why a number of two parts or more cannot start a new list, and the forms that work: the number that goes on from the
 * numbered line above (`p`), the first level typed before the words of a heading above with no number, or a line of
 * the first level above it.
 */
function noFirst(seq: Seq, m: Marked, p: Numbered | null): string {
  const first = `${m.clause.prefix}${m.clause.parts[0] ?? 1}${m.clause.end}`;
  const starts = `${m.label} starts a new list below its first level`;
  if (p !== null && p.clause !== null) {
    const above = `${p.clause.prefix}${p.clause.parts.join(".")}${p.clause.end}`;
    return `${starts}: write ${nextOf(p.clause, m.clause.parts.length)} here to go on from ${above} above it, or the line of its first level, ${first} and its words, above it.`;
  }
  let heading: BlockLine | null = null;
  for (let j = m.k - 1; j >= 0 && heading === null; j--) {
    const line = seq.entries[j]?.line;
    if (line?.kind === "block" && line.marker?.m === "heading") heading = line;
  }
  if (heading === null || heading.label !== null || p !== null)
    return `${starts}: write the line of its first level, ${first} and its words, above it.`;
  const typed = blockText(null, { ...heading, meta: [] }).replace(/^(#+ )/u, `$1${first} `);
  return `${starts}, and the heading above it has no number: type ${first} before its words, as ${typed}, or write a line ${first} and its words above this one.`;
}

/**
 * The lines of one prefix in a run, in order, that the outline may number: all of them where one number has two parts,
 * else the item lines and headings where they have a prefix ("C1", "Schedule 1"); two or more, but for one item line
 * or heading that goes on from a numbered line above (`joins`) or is a prefixed clause of two parts ("C1.1"). A bare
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

/**
 * Each line of `take` placed in a list, or the refusal of the first that cannot be, for an item line of a clause
 * outline; plain lines and headings that do not go on, and bare figures of two parts with no first level ("1.5 kg"),
 * stay as typed. `taken` gains each line placed.
 */
function outline(
  seq: Seq,
  take: readonly Marked[],
  from: number,
  taken: Map<number, Numbered>,
  out: Sink,
): void {
  const first = take[0];
  if (first === undefined) return;
  const plans = new Map<number, Numbered>(taken);
  const forms: string[] = [];
  const placedAt: { m: Marked; plan: OutlinePlan; level: number }[] = [];
  for (const m of take) {
    const above = nearest(seq, m.k, from, plans);
    const p = placed(m, above);
    const fresh = p === null && m.clause.parts.length === 1;
    if (p === null && !fresh) return refused(seq, take, m, noFirst(seq, m, above), out);
    if (p !== null && "said" in p) return refused(seq, take, m, p.said, out);
    const at = p ?? { plan: { start: "number", outline: forms } as const, level: 0 };
    if (p === null) forms[0] ??= m.label;
    else if ("after" in at.plan) forms[at.level] ??= m.label;
    plans.set(m.k, {
      clause: m.clause,
      parts: m.clause.parts.length,
      level: at.level,
      plan: at.plan,
      ...(p === null ? { starts: m.k } : {}),
      ...((seq.entries[m.k]?.line as BlockLine).marker?.m === "heading" ? { heading: true } : {}),
    });
    placedAt.push({ m, plan: at.plan, level: at.level });
  }
  for (const { m, plan, level } of placedAt) {
    const e = seq.entries[m.k] as Entry;
    const line = e.line as BlockLine;
    e.line = {
      ...line,
      marker: line.marker?.m === "heading" ? line.marker : { m: "item", level: level + 1 },
      text: m.rest,
    };
    e.kind = "number";
    const typed = line.marker?.m === "item" ? { typed: line.marker.level } : {};
    e.outline = { plan, level: level + 1, form: m.label, ...typed };
    taken.set(m.k, plans.get(m.k) as Numbered);
    out.notes.push({ note: "label_dropped", at: line.at });
  }
}

/** The refusal of line `m`, for an item line of a clause outline; the others stay as typed. */
function refused(seq: Seq, take: readonly Marked[], m: Marked, said: string, out: Sink): void {
  const first = take[0] as Marked;
  const items = take.some((x) => (seq.entries[x.k]?.line as BlockLine).marker?.m === "item");
  const clauses = first.clause.prefix !== "" || take.some((x) => x.clause.parts.length === 1);
  if (!items || !clauses) return;
  const e = seq.entries[m.k] as Entry;
  const line = e.line as BlockLine;
  const refusal = { code: "not_expressible" as const, capability: null, said };
  out.problems.push(problem(refusal, line.at, blockText(null, line), null));
  e.refused = true;
}

/** A line an outline took, as the save read it: its number off its words, an item at its list's level. */
export function outlined(line: BlockLine, level: number): BlockLine {
  const lead = leadOf(line.text);
  if (lead === null) return line;
  const marker = line.marker?.m === "heading" ? line.marker : { m: "item" as const, level };
  return { ...line, marker, label: null, text: lead.rest };
}

/**
 * Each run of new body lines read for clause numbers, before readLists reads typed numbers (lists.ts): the lines an
 * outline takes carry its plan (`Entry.outline`), which listPlan follows (list-plan.ts), and are kept by "file:line" in
 * `read`, with their level and number, which the read-back reads as outlined() does and checks the number of.
 */
export function readOutlines(seq: Seq, read: Outlined, out: Sink): void {
  if (seq.group !== "body" || !seq.entries.some(isNew)) return;
  const taken = new Map<number, Numbered>();
  const own = new Set(seq.entries.flatMap((e) => clauseOf(e)?.clause.prefix ?? []));
  let k = 0;
  while (k < seq.entries.length) {
    if (!isNew(seq.entries[k])) {
      k++;
      continue;
    }
    const from = k;
    const marked: Marked[] = [];
    for (; isNew(seq.entries[k]); k++) {
      const line = seq.entries[k]?.line as BlockLine;
      const lead = headingTagged(line) ? null : leadOf(line.text);
      if (lead !== null && labelPrefix(lead.clause.prefix, own)) marked.push({ k, ...lead });
    }
    // Lines of one prefix in a row are one outline; another prefix starts the next.
    const groups: Marked[][] = [];
    for (const m of marked)
      if (groups.at(-1)?.[0]?.clause.prefix === m.clause.prefix) groups.at(-1)?.push(m);
      else groups.push([m]);
    for (const group of groups) {
      // "# Part 2" and nothing after it: a list would take the number and leave a line with no words.
      if (group.some((m) => m.rest.length === 0 && (seq.entries[m.k]?.line as BlockLine).marker?.m !== "item")) continue;
      const g = numbersOf(seq, group, from, taken);
      const head = g[0];
      const p = head === undefined ? null : placed(head, nearest(seq, head.k, from, taken));
      outline(seq, takers(seq, g, p !== null && !("said" in p)), from, taken, out);
    }
    for (const m of marked) {
      const e = seq.entries[m.k];
      if (e?.outline !== undefined)
        read.set(`${e.line.at.file}:${e.line.at.line}`, { level: e.outline.level, label: m.label });
    }
  }
}
