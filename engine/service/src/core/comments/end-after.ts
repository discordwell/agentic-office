// A comment whose range takes in kept words and then words a deletion strikes ends its range directly after those
// deleted words, outside the deletion, with its reference inside the deletion before the end. Ruling 2026-12-17: this
// form, not Word's own with the end and the reference both inside the deletion. Word draws both alike, and Accept takes
// the comment with its deletion in both; LibreOffice reads Word's own as deleting the whole range, kept words too.
// Where the session's own deletion runs on past the range, it is split there, as Word splits a revision at a comment's
// mark: the halves read as one change (revisions/read/halves.ts). A range on deleted words alone is left as it is.
import { ownStamp, type TurnStamp } from "@agentic-office/types";
import { referenceRun } from "../revisions/read/halves.ts";
import { reopenTags } from "../revisions/write/xml.ts";
import { attr, children, nameElements, type Named } from "../wml/index.ts";
import { text } from "../wml/names.ts";
import { elementRange, spliceXml, tagName, tokenizeXml, type XmlSplice } from "../xml/index.ts";

const DELETING = new Set(["w:del", "w:moveFrom"]);
const ADDING = new Set(["w:ins", "w:moveTo"]);
const SLOT: Readonly<Record<string, number>> = {
  "w:commentRangeStart": 0,
  "w:commentRangeEnd": 1,
  "w:commentReference": 2,
};

/** A comment's end mark inside a deletion and its reference run beside it. */
interface Inside {
  readonly end: number;
  readonly ref: number;
  /** The deletion that holds the end, or with `between`, the deletion of runs the end directly follows. */
  readonly del: number;
  readonly between: boolean;
}

/** The nearest w:del or w:moveFrom around element `i` within its paragraph, or -1. */
function around(n: Named, i: number, names: ReadonlySet<string>): number {
  for (let p = n.t.parent[i] ?? -1; p >= 0 && n.name[p] !== "w:p"; p = n.t.parent[p] ?? -1)
    if (names.has(n.name[p] ?? "")) return p;
  return -1;
}

/** A comment's range mark or a run that holds only a comment's reference: what a range's end sits among. */
const passed = (n: Named, i: number): boolean =>
  n.name[i] === "w:commentRangeStart" || n.name[i] === "w:commentRangeEnd" || referenceRun(n, i);

/** The sibling elements of `i` that are not passed: the nearest before it and after it, -1 for none. */
function beside(n: Named, i: number): { before: number; after: number } {
  const kin = children(n, n.t.parent[i] ?? -1).filter((c) => c === i || !passed(n, c));
  const k = kin.indexOf(i);
  return { before: kin[k - 1] ?? -1, after: kin[k + 1] ?? -1 };
}

/** Each comment's start, end and reference element in story `n`, by w:id, where it has exactly one of each. */
function marksOf(n: Named): Map<string, number[]> {
  const out = new Map<string, number[]>();
  const twice = new Set<string>();
  for (let i = 0; i < n.t.count; i++) {
    const k = SLOT[n.name[i] ?? ""];
    if (k === undefined) continue;
    const id = attr(n, i, "w", "id") ?? "";
    const m = out.get(id) ?? [];
    if (m[k] !== undefined) twice.add(id);
    m[k] = i;
    out.set(id, m);
  }
  for (const id of twice) out.delete(id);
  return out;
}

/**
 * Where comment `marks` ends inside a deletion after kept words its range takes in, or null: its start is in no
 * deletion, kept words lie in its range and deleted ones last, and its end is in a deletion or between two deletions
 * of runs, with its reference's run beside it, after it among marks.
 */
function insideOf(n: Named, marks: readonly number[]): Inside | null {
  const [start, end, reference] = marks;
  if (start === undefined || end === undefined || reference === undefined) return null;
  const ref = n.t.parent[reference] ?? -1;
  if (end < start || around(n, start, DELETING) >= 0 || !referenceRun(n, ref)) return null;
  const next = beside(n, end).after;
  if (n.t.parent[ref] !== n.t.parent[end] || (next >= 0 && next < ref)) return null;
  let kept = false;
  let gone = false;
  for (let i = start + 1; i < end; i++) {
    const name = n.name[i];
    if (name !== "w:t" && name !== "w:delText") continue;
    if (n.t.source.slice(n.t.start[i + 1], n.t.start[n.t.pair[i] ?? i]).trim() === "") continue;
    gone = around(n, i, DELETING) >= 0;
    if (!gone && around(n, i, ADDING) < 0) kept = true;
  }
  if (!kept || !gone) return null;
  const del = around(n, end, DELETING);
  if (del >= 0) return { end, ref, del, between: false };
  const { before, after } = beside(n, end);
  if (!DELETING.has(n.name[before] ?? "") || !DELETING.has(n.name[after] ?? "")) return null;
  return { end, ref, del: before, between: true };
}

/** The comments of story `n` whose range ends inside a deletion after kept words, by w:id. */
export function endsInside(n: Named): Set<string> {
  if (!n.t.source.includes("commentRangeEnd")) return new Set();
  return new Set([...marksOf(n)].flatMap(([id, m]) => (insideOf(n, m) === null ? [] : [id])));
}

const source = (n: Named, i: number): string => {
  const r = elementRange(n.t, i);
  return n.t.source.slice(r.from, r.to);
};

/**
 * What follows element `i` inside its deletion, but marks and reference runs: "none", "space" for runs of white space
 * alone, or "words".
 */
function rest(n: Named, i: number): "none" | "space" | "words" {
  const kin = children(n, n.t.parent[i] ?? -1);
  const after = kin.slice(kin.indexOf(i) + 1).filter((c) => !passed(n, c));
  if (after.length === 0) return "none";
  return after.every((c) => n.name[c] === "w:r" && text(n, c).trim() === "") ? "space" : "words";
}

/** A comment whose range ends inside a deletion after kept words: its w:id, and the author of that deletion. */
export interface EndInside {
  readonly id: string;
  readonly author: string;
  readonly date: string;
}

/**
 * `xml`, a story part's text, with each comment `which` names whose range ends inside a deletion after kept words
 * moved to form F2: its reference's run inside the deletion, its end directly after the deleted words. A deletion
 * that runs on past the range is split there only where it is the session's own (`stamp`), `fresh` giving its second
 * half's id. Another author's stays whole: the end goes after it where only white space follows, else the comment is
 * left as it is.
 */
export function endsAfterDeletion(
  xml: string,
  which: (end: EndInside) => boolean,
  stamp: TurnStamp,
  fresh: () => number,
): string {
  if (!xml.includes("commentRangeEnd")) return xml;
  const read = tokenizeXml(xml);
  if (!read.ok) throw new RangeError(`a story no longer reads: ${read.fault.detail}`);
  const n = nameElements(read.tokens);
  const t = n.t;
  const moves = [...marksOf(n)]
    .flatMap(([id, m]) => {
      const inside = insideOf(n, m);
      if (inside === null) return [];
      const end = {
        id,
        author: attr(n, inside.del, "w", "author") ?? "",
        date: attr(n, inside.del, "w", "date") ?? "",
      };
      // The session's own deletion is split where words or white space follow the end; another author's is not.
      const own = ownStamp(stamp, end.author, end.date);
      const after = inside.between ? "none" : rest(n, inside.end);
      if (!which(end) || (!own && after === "words")) return [];
      return [{ ...inside, whole: after === "none" || !own }];
    })
    .sort((a, b) => a.end - b.end);
  const splices: XmlSplice[] = [];
  // The ends that split one deletion at one place, among marks: their references before the split, their ends in it.
  const splits: { first: number; del: number; refs: string[]; ends: string[] }[] = [];
  for (const m of moves) {
    splices.push({ ...elementRange(t, m.ref), text: "" }, { ...elementRange(t, m.end), text: "" });
    if (m.whole) {
      const close = t.start[t.pair[m.del] ?? m.del] ?? 0;
      const behind = elementRange(t, m.del).to;
      splices.push(
        { from: close, to: close, text: source(n, m.ref) },
        { from: behind, to: behind, text: source(n, m.end) },
      );
      continue;
    }
    const kin = children(n, t.parent[m.end] ?? -1);
    const prior = splits.find(
      (s) => s.del === m.del && kin.every((c) => c <= s.first || c >= m.end || passed(n, c)),
    );
    const split = prior ?? { first: m.end, del: m.del, refs: [], ends: [] };
    split.refs.push(source(n, m.ref));
    split.ends.push(source(n, m.end));
    if (prior === undefined) splits.push(split);
  }
  for (const s of splits) {
    const chain: number[] = [];
    for (let p = t.parent[s.first] ?? -1; p >= 0; p = t.parent[p] ?? -1) {
      chain.push(p);
      if (p === s.del) break;
    }
    const shut = chain.map((p) => `</${tagName(t, p)}>`).join("");
    const at = elementRange(t, s.first).from;
    const markup = `${s.refs.join("")}${shut}${s.ends.join("")}${reopenTags(t, chain, fresh)}`;
    splices.push({ from: at, to: at, text: markup });
  }
  return splices.length === 0 ? xml : spliceXml(xml, splices);
}
