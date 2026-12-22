// Words typed back where the turn's own pending changes took them: the changes are rejected and nothing is written, so a
// line written back as it was leaves no change, as an undo of your own deletion does in Word. A whole line is taken back
// where it is typed as it stood before all of them, with the marks its words had; else only a deletion of text, tabs
// and breaks wholly the turn's own, and only when it sits in the region or at one of its ends and holds the very words
// the region writes, with the marks they take.
import type { Mark } from "@agentic-office/contracts";
import { PARAGRAPH_BREAK, type Region } from "../../ops/diff.ts";
import type { GoneSeg, Layout, Segment } from "../../ops/layout.ts";
import { marksOf } from "../../styles/index.ts";
import type { Named, Revision } from "../../wml/index.ts";
import type { XmlSplice } from "../../xml/index.ts";
import { rejectedChange } from "./decide.ts";

const revsOf = (s: Segment): readonly Revision[] => (s.k === "text" || s.k === "char" ? s.leaf.revs : s.revs);

/** Each UTF-16 unit of `text`, as offsets count, with the marks it shows; a space's are not seen. */
const units = (text: string, marks: readonly Mark[]): string[] =>
  text.split("").map((ch) => (/\s/u.test(ch) ? ch : [ch, ...marks].join(" ")));

const unitsOf = ({ text, leaf }: GoneSeg): string[] => units(text ?? "\u0000", leaf === undefined ? [] : marksOf(leaf.props));

const alike = (a: readonly string[], b: readonly string[]): boolean => a.length === b.length && a.every((u, k) => u === b[k]);

/** The marks of each character of the line's text, by its offset. */
function marksIn(layout: Layout): (readonly Mark[])[] {
  const out: (readonly Mark[])[] = [];
  for (const s of layout.segments)
    if (s.k === "text" || s.k === "char") out.push(...Array<readonly Mark[]>(s.to - s.from).fill(marksOf(s.leaf.props)));
    else if (s.k === "atom") out.push(...Array<readonly Mark[]>(s.to - s.from).fill([]));
  return out;
}

/** The marks that region `r`'s words take where it names none: those of the words they replace, or of those before. */
const marksAt = (marks: readonly (readonly Mark[])[], r: Region): readonly Mark[] =>
  (r.from < r.to ? marks[r.from] : (marks[r.from - 1] ?? marks[r.from])) ?? [];

/** The splices that take back every pending change of a line that `regions` type as it stood before them, or null. */
export function lineTakenBack(
  n: Named,
  layout: Layout,
  own: (r: Revision) => boolean,
  regions: readonly Region[],
): XmlSplice[] | null {
  const revs = layout.segments.flatMap(revsOf);
  if (!revs.some((r) => r.kind === "del") || !revs.every((r) => own(r) && (r.kind === "del" || r.kind === "ins"))) return null;
  const before: string[] = [];
  const now: string[] = [];
  const marks = marksIn(layout);
  const kept = (from: number, to: number): string[] =>
    Array.from({ length: to - from }, (_, k) => units(layout.text[from + k] ?? "", marks[from + k] ?? [])).flat();
  for (const s of layout.segments) {
    if (s.k === "gone" && s.text === null) return null;
    if (revsOf(s).some((r) => r.kind === "ins")) continue;
    before.push(...(s.k === "gone" ? unitsOf(s) : kept(s.from, s.to)));
  }
  let at = 0;
  for (const r of regions) {
    now.push(...kept(at, r.from));
    for (const run of r.runs ?? [{ text: r.text, marks: null }]) now.push(...units(run.text, run.marks ?? marksAt(marks, r)));
    at = r.to;
  }
  now.push(...kept(at, layout.text.length));
  if (!alike(now, before)) return null;
  return [...new Set(revs.map((r) => r.at))].flatMap((el) => rejectedChange(n, el));
}

/** The splices that take back the own deletion beside region `r` whose words `r` types again, or null. */
export function takenBack(
  n: Named,
  layout: Layout,
  own: (r: Revision) => boolean,
  r: Region,
): XmlSplice[] | null {
  if (r.text === "" || r.runs !== undefined || r.text.includes(PARAGRAPH_BREAK)) return null;
  const gone = layout.segments.filter(
    (s): s is GoneSeg => s.k === "gone" && s.from >= r.from && s.from <= r.to,
  );
  const typed = units(r.text, marksAt(marksIn(layout), r));
  for (const at of new Set(gone.map((s) => s.from))) {
    const group = gone.filter((s) => s.from === at);
    const ours = group.every(
      (s) => s.revs.length > 0 && s.revs.every((x) => x.kind === "del" && own(x)),
    );
    if (!ours || !alike(group.flatMap(unitsOf), typed)) continue;
    return [...new Set(group.flatMap((s) => s.revs.map((x) => x.at)))].flatMap((el) =>
      rejectedChange(n, el),
    );
  }
  return null;
}
