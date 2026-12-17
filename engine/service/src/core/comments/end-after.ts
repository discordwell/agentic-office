// A comment whose range takes in kept words and then words a deletion strikes ends its range directly after those
// deleted words, outside the deletion, its reference right after the end, before any insertion that follows. Ruling
// 2026-12-17: this form, not Word's own with the end and the reference inside the deletion. With it no word and no
// comment is lost in Word or LibreOffice in any view, and the comment stays on the kept word if the deletion is
// accepted; LibreOffice reads Word's own as deleting the whole range, the kept word too.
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

/** The nearest w:del or w:moveFrom around element `i` within its paragraph, or -1. */
function around(n: Named, i: number, names: ReadonlySet<string>): number {
  for (let p = n.t.parent[i] ?? -1; p >= 0 && n.name[p] !== "w:p"; p = n.t.parent[p] ?? -1)
    if (names.has(n.name[p] ?? "")) return p;
  return -1;
}

/** A comment's range mark or a run that holds only a comment's reference: what a range's end sits among. */
const passed = (n: Named, i: number): boolean =>
  n.name[i] === "w:commentRangeStart" || n.name[i] === "w:commentRangeEnd" || referenceRun(n, i);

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
 * The deletion that holds comment `marks`'s end and its reference's run, after kept words its range takes in, or -1:
 * its start is in no deletion, kept words lie in its range and deleted ones last, and its end and reference's run are
 * children of one deletion.
 */
function deletionOf(n: Named, marks: readonly number[]): number {
  const [start, end, reference] = marks;
  if (start === undefined || end === undefined || reference === undefined) return -1;
  const ref = n.t.parent[reference] ?? -1;
  const del = n.t.parent[end] ?? -1;
  if (end < start || around(n, start, DELETING) >= 0 || !referenceRun(n, ref)) return -1;
  if (!DELETING.has(n.name[del] ?? "") || n.t.parent[ref] !== del) return -1;
  let kept = false;
  let gone = false;
  for (let i = start + 1; i < end; i++) {
    const name = n.name[i];
    if (name !== "w:t" && name !== "w:delText") continue;
    if (n.t.source.slice(n.t.start[i + 1], n.t.start[n.t.pair[i] ?? i]).trim() === "") continue;
    gone = around(n, i, DELETING) >= 0;
    if (!gone && around(n, i, ADDING) < 0) kept = true;
  }
  return kept && gone ? del : -1;
}

/**
 * `xml`, a story part's text, with the end and the reference of each comment `which` names that sit inside a deletion
 * after kept words moved out, directly after the deleted words. A deletion that runs on past them is split there only
 * where it is the session's own (`stamp`), `fresh` giving its second half's id. Another author's stays whole: the
 * marks go after it where only white space follows, else they stay where they are.
 */
export function endsAfterDeletion(
  xml: string,
  which: (id: string) => boolean,
  stamp: TurnStamp,
  fresh: () => number,
): string {
  if (!xml.includes("commentRangeEnd")) return xml;
  const read = tokenizeXml(xml);
  if (!read.ok) throw new RangeError(`a story no longer reads: ${read.fault.detail}`);
  const n = nameElements(read.tokens);
  const t = n.t;
  // The marks to move, by the deletion that holds them.
  const byDel = new Map<number, number[]>();
  for (const [id, m] of marksOf(n)) {
    const del = which(id) ? deletionOf(n, m) : -1;
    if (del < 0) continue;
    byDel.set(del, [...(byDel.get(del) ?? []), m[1] ?? -1, n.t.parent[m[2] ?? -1] ?? -1]);
  }
  const splices: XmlSplice[] = [];
  for (const [del, marks] of byDel) {
    const kin = children(n, del);
    const [first, last] = [Math.min(...marks), Math.max(...marks)];
    const block = kin.filter((c) => c >= first && c <= last);
    if (block.some((c) => !passed(n, c))) continue;
    const after = kin.filter((c) => c > last);
    const space = after.every((c) => n.name[c] === "w:r" && text(n, c).trim() === "");
    const own = ownStamp(stamp, attr(n, del, "w", "author"), attr(n, del, "w", "date"));
    if (after.length > 0 && !own && !space) continue;
    const from = elementRange(t, first).from;
    const to = elementRange(t, last).to;
    const moved = t.source.slice(from, to);
    if (after.length === 0 || !own) {
      const behind = elementRange(t, del).to;
      splices.push({ from, to, text: "" }, { from: behind, to: behind, text: moved });
    } else {
      const shut = `</${tagName(t, del)}>`;
      splices.push({ from, to, text: `${shut}${moved}${reopenTags(t, [del], fresh)}` });
    }
  }
  return splices.length === 0 ? xml : spliceXml(xml, splices);
}
