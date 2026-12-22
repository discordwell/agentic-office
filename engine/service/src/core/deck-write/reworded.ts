// A copied paragraph given other words. Where its runs have several looks and it keeps some of its words, each kept
// word stays in the look of its own run and each other takes the look of the words it stands for, as when words are
// changed in place (words.ts); a paragraph of one look, or one that keeps no word, takes for all of them the look most
// of its letters have (inMainLook). No link goes along, and marked text shows exactly its marks.
import type { Mark } from "@agentic-office/contracts";
import type { MarkSpan } from "@agentic-office/types";
import { isCounted, wordDiff, type Kept } from "../ops/diff.ts";
import { attrOf, newEl, type El } from "./el.ts";
import { onRuns, paraText, type Item, type Para } from "./para.ts";
import { baseOf, lookOf, proofed, spots, unlinked, withBreaks, withMarks, type Spot } from "./words.ts";

/** Words of the new text, from one place to another, and the run whose look they take. */
interface Stretch {
  readonly from: number;
  readonly to: number;
  readonly rPr: El | null;
}

const lookAt = (p: Para, k: number | null | undefined): El | null => {
  const x = k === null || k === undefined ? undefined : p.items[k];
  const rPr = x?.kind === "run" ? proofed(x.rPr) : null;
  return rPr === null ? null : unlinked(rPr);
};

/** The marks a run states for itself. */
const stated = (rPr: El | null): Mark[] =>
  (["b", "i"] as const).filter((m) => rPr !== null && ["1", "true"].includes(attrOf(rPr, m) ?? ""));

/** A kept word's stretches: the document's own characters by their runs, one spelled otherwise by its first. */
function keptIn(p: Para, at: readonly Spot[], k: Kept): Stretch[] {
  const [doc, end] = [k.doc, k.doc + k.docText.length];
  if (k.docText !== k.givenText)
    return [{ from: k.given, to: k.given + k.givenText.length, rPr: lookAt(p, baseOf(p, at, { from: doc, to: end }).base) }];
  return at
    .filter((s) => s.from < end && s.to > doc)
    .map((s) => {
      const [from, to] = [Math.max(s.from, doc), Math.min(s.to, end)];
      return { from: from - doc + k.given, to: to - doc + k.given, rPr: lookAt(p, baseOf(p, at, { from, to }).base) };
    });
}

/** Each stretch of `text` with the look it takes of `p`'s runs; null where it keeps none of `p`'s words. */
function stretches(p: Para, text: string): Stretch[] | null {
  const { regions, kept } = wordDiff(paraText(p), 0, text, false);
  if (!kept.some((k) => isCounted(k.givenText) && k.givenText !== "↵")) return null;
  const at = spots(p);
  const other = regions.flatMap((r) => {
    const from = r.at ?? 0;
    return r.text === "" ? [] : [{ from, to: from + r.text.length, rPr: lookAt(p, baseOf(p, at, r).base) }];
  });
  return [...kept.flatMap((k) => keptIn(p, at, k)), ...other].sort((x, y) => x.from - y.from);
}

/** A paragraph holding one run of it alone, of the look most of its letters have: a number set bold before its words is no look of theirs. */
export function inMainLook(like: Para): Para {
  const runs = like.items.flatMap((x, k) => (x.kind === "run" ? [{ x, look: lookOf(lookAt(like, k)) }] : []));
  const letters = (look: string): number => runs.reduce((n, r) => (r.look === look ? n + r.x.text.trim().length : n), 0);
  const [main] = runs.toSorted((a, b) => letters(b.look) - letters(a.look));
  return main === undefined ? like : { ...like, items: [main.x] };
}

/** `like`'s runs written as `text`, or null where every word of it takes one look. */
export function rewordedItems(like: Para, text: string, marks: readonly MarkSpan[]): Item[] | null {
  const p = onRuns(like);
  if (p.items.some((x) => x.kind === "atom" && x.what !== "break")) return null;
  const looks = new Set(p.items.flatMap((x, k) => (x.kind === "run" ? [lookOf(lookAt(p, k))] : [])));
  const parts = looks.size < 2 ? null : stretches(p, text);
  if (parts === null) return null;
  const spans = marks.length === 0 ? [{ from: 0, to: text.length, marks: null }] : marks;
  const out: { rPr: El | null; text: string }[] = [];
  for (const s of spans)
    for (const x of parts) {
      const words = text.slice(Math.max(s.from, x.from), Math.min(s.to, x.to));
      if (words === "" || x.to <= s.from || x.from >= s.to) continue;
      const rPr = s.marks === null ? x.rPr : withMarks(x.rPr ?? newEl(`${p.pfx}rPr`), s.marks, stated(x.rPr));
      const last = out.at(-1);
      if (last !== undefined && lookOf(last.rPr) === lookOf(rPr)) last.text += words;
      else out.push({ rPr, text: words });
    }
  return out.flatMap((x) => withBreaks(p.pfx, x.rPr, x.text, null));
}
