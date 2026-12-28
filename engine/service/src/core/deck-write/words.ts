// The word regions of a replace written into one paragraph's runs. A run the edit does not reach keeps its bytes.
// New words take the a:rPr of the run they replace, else of the run before them at an insertion point, else of the
// run after them at the paragraph's start, else the paragraph's a:endParaRPr; so no property the paragraph did not
// have is added. Beside a figure set apart by its size or colour they take the look of the words it stands with. A linked run's link goes with its words: words that replace linked words keep it, and words only
// inserted beside a link take the look and not the link (inferred). Proofing marks dirty and err leave every run the
// edit writes. Marked new text shows exactly its marks; the rest of its look is the base run's. New text in the
// look of a run beside it goes into that run, so words of one look stay one run.
import type { Mark } from "@agentic-office/contracts";
import { A } from "../pml/xml.ts";
import type { NewRun, Region } from "../ops/diff.ts";
import { words } from "../ops/words.ts";
import { attrOf, FILLS, newEl, RPR_ATTRS, RPR_KIDS, withAttr, withKid, writeEl, type El } from "./el.ts";
import type { Item, Para } from "./para.ts";

/** The six marks a run shows, for the base run of new text. */
export type MarksOf = (index: number | null) => readonly Mark[];

type Seg =
  | { readonly k: "keep"; readonly item: number; readonly from: number; readonly to: number }
  | {
      readonly k: "new";
      readonly base: number | null;
      readonly text: string;
      readonly marks: readonly Mark[] | null;
      readonly unlink: boolean;
    };

export interface Spot {
  readonly item: number;
  readonly from: number;
  readonly to: number;
}

export function spots(p: Para): Spot[] {
  let at = 0;
  return p.items.map((x, item) => {
    const s = { item, from: at, to: at + x.text.length };
    at = s.to;
    return s;
  });
}

const isRun = (p: Para, k: number): boolean => p.items[k]?.kind === "run";

const LETTER = /\p{L}/u;
const lettersOf = (s: string): number => s.match(/\p{L}/gu)?.length ?? 0;

const fillOf = (rPr: El | null): string => rPr?.kids.find((k) => k.ns === A && FILLS.includes(k.local))?.xml ?? "";
const sizeOf = (rPr: El | null): string => (rPr === null ? "" : (attrOf(rPr, "sz") ?? ""));

/**
 * The run in whose look a paragraph's words stand: its first, or, where that one is set apart by a size or a colour of
 * its own, a large first letter, a figure, a lead-in, the one with the most letters.
 */
export function wordsRun(p: Para): Extract<Item, { kind: "run" }> | undefined {
  const runs = p.items.flatMap((x) => (x.kind === "run" ? [x] : []));
  const [first] = runs;
  const most = runs.toSorted((a, b) => lettersOf(b.text) - lettersOf(a.text))[0];
  if (first === undefined || most === undefined || lettersOf(most.text) <= lettersOf(first.text)) return first;
  return sizeOf(first.rPr) !== sizeOf(most.rPr) || fillOf(first.rPr) !== fillOf(most.rPr) ? most : first;
}

/** Whether run k ends within a word, as a large first letter does. */
const isWithinWord = (p: Para, k: number): boolean => /[\p{L}\p{N}]$/u.test(p.items[k]?.text ?? "") && /^[\p{L}\p{N}]/u.test(p.items[k + 1]?.text ?? "");

/**
 * The run whose look new words take where the one at their place is a figure alone, `71%`, or a word's first letter, set
 * apart from the words it stands with: the one with the most letters among the words they replace, else in the
 * paragraph. Null for no such run.
 */
function pastFigure(p: Para, at: readonly Spot[], k: number, r: Pick<Region, "from" | "to">, text: string): number | null {
  const its = p.items[k]?.text ?? "";
  const isFigure = !LETTER.test(its) && /\p{N}/u.test(its);
  if (!LETTER.test(text) || !(isFigure || isWithinWord(p, k))) return null;
  const s = at[k];
  // Words in the figure's own place alone, `most` for `71%`, are set apart as it was.
  if (r.to > r.from && s !== undefined && r.to <= s.to) return null;
  const most = (spots: readonly Spot[]): number | null => {
    const [best] = spots
      .filter((x) => isRun(p, x.item) && x.item !== k)
      .map((x) => [x.item, lettersOf(p.items[x.item]?.text ?? "")] as const)
      .filter(([, n]) => n > 0)
      .sort((a, b) => b[1] - a[1]);
    return best?.[0] ?? null;
  };
  return most(at.filter((x) => x.from < r.to && x.to > r.from)) ?? most(at);
}

/** The run whose look new text at `from` takes, and whether it takes only its look and not its link. */
export function baseOf(
  p: Para,
  at: readonly Spot[],
  r: Pick<Region, "from" | "to">,
  text = "",
): { base: number | null; unlink: boolean } {
  const found = baseAt(p, at, r);
  const words = found.base === null ? null : pastFigure(p, at, found.base, r, text);
  return words === null ? found : { base: words, unlink: true };
}

function baseAt(p: Para, at: readonly Spot[], r: Pick<Region, "from" | "to">): { base: number | null; unlink: boolean } {
  const holding = (o: number): number | undefined => at.find((s) => s.from <= o && o < s.to)?.item;
  if (r.to > r.from) {
    const k = holding(r.from);
    if (k !== undefined && isRun(p, k)) return { base: k, unlink: false };
  }
  const before = r.from > 0 ? holding(r.from - 1) : undefined;
  const after = holding(r.from);
  if (before !== undefined && isRun(p, before)) return { base: before, unlink: after !== before };
  if (after !== undefined && isRun(p, after)) return { base: after, unlink: true };
  for (let k = (before ?? p.items.length) - 1; k >= 0; k--)
    if (isRun(p, k)) return { base: k, unlink: true };
  for (let k = 0; k < p.items.length; k++) if (isRun(p, k)) return { base: k, unlink: true };
  return { base: null, unlink: true };
}

function segments(p: Para, regions: readonly Region[]): Seg[] {
  const at = spots(p);
  const out: Seg[] = [];
  let pos = 0;
  const keep = (from: number, to: number): void => {
    for (const s of at) {
      const a = Math.max(from, s.from);
      const b = Math.min(to, s.to);
      if (a < b || (s.from === s.to && s.from >= from && s.from < to))
        out.push({ k: "keep", item: s.item, from: a - s.from, to: b - s.from });
    }
  };
  for (const r of regions) {
    keep(pos, r.from);
    const { base, unlink } = baseOf(p, at, r, r.text);
    const runs: readonly NewRun[] = r.runs ?? [{ text: r.text, marks: null }];
    for (const n of runs)
      if (n.text !== "") out.push({ k: "new", base, text: n.text, marks: n.marks, unlink });
    pos = r.to;
  }
  keep(pos, at.at(-1)?.to ?? 0);
  return out;
}

/** a:rPr with dirty and err removed: PowerPoint's proofing marks, dropped from a run the edit writes. */
export function proofed(rPr: El | null): El | null {
  if (rPr === null) return null;
  return withAttr(withAttr(rPr, "dirty", null, RPR_ATTRS), "err", null, RPR_ATTRS);
}

const MARK_ATTR: readonly (readonly [Mark, string, string, string])[] = [
  ["b", "b", "1", "0"],
  ["i", "i", "1", "0"],
  ["u", "u", "sng", "none"],
  ["s", "strike", "sngStrike", "noStrike"],
];

/** rPr turned to show exactly `want` where the base run shows `have`; every other property kept. */
export function withMarks(rPr: El, want: readonly Mark[], have: readonly Mark[]): El {
  let out = rPr;
  for (const [m, name, on, off] of MARK_ATTR)
    if (want.includes(m) !== have.includes(m))
      out = withAttr(out, name, want.includes(m) ? on : off, RPR_ATTRS);
  const script = (ms: readonly Mark[]): string =>
    ms.includes("sup") ? "30000" : ms.includes("sub") ? "-25000" : "0";
  if (script(want) !== script(have)) out = withAttr(out, "baseline", script(want), RPR_ATTRS);
  return out;
}

/** `rPr` with no link in it. */
export const unlinked = (rPr: El): El =>
  withKid(withKid(rPr, ["hlinkClick"], A, null, RPR_KIDS), ["hlinkMouseOver"], A, null, RPR_KIDS);

/** The a:rPr of new text on base `k`: its proofed copy, the link dropped where it only stands beside one. */
function rPrFor(p: Para, s: Extract<Seg, { k: "new" }>, marksOf: MarksOf): El | null {
  const base = s.base === null ? null : p.items[s.base];
  let rPr: El | null;
  if (base?.kind === "run") rPr = proofed(base.rPr);
  else rPr = p.end === null ? null : proofed({ ...p.end, qname: `${p.pfx}rPr` });
  if (rPr !== null && s.unlink) rPr = unlinked(rPr);
  if (s.marks === null) return rPr;
  const index = base?.kind === "run" ? base.index : null;
  const marked = withMarks(rPr ?? newEl(`${p.pfx}rPr`), s.marks, marksOf(index));
  return rPr === null && lookOf(marked) === "" ? null : marked;
}

interface Group {
  readonly rPr: El | null;
  readonly text: string;
  /** The run its words are kept from, null for new text; `fresh`: some of its words are new. */
  readonly item: number | null;
  readonly fresh: boolean;
  /** The item a group that only keeps it whole stands for, written back as it was. */
  readonly whole: number | null;
  readonly index: number | null;
}

/** A run's properties as a look: none and an empty a:rPr are one. */
export const lookOf = (rPr: El | null): string =>
  rPr === null || rPr.attrs.length + rPr.kids.length === 0 ? "" : JSON.stringify([rPr.attrs, rPr.kids]);

/**
 * Adds a group to the paragraph's: to the last one where both keep words of one run, or where one of them is new text
 * and their looks are the same, so an edit leaves words of one look in one run.
 */
function grow(order: (Group | Item)[], g: Group): void {
  const last = order.at(-1);
  if (last === undefined || !("fresh" in last)) {
    order.push(g);
    return;
  }
  const kept = !last.fresh && !g.fresh;
  if (kept ? last.item !== g.item : lookOf(last.rPr) !== lookOf(g.rPr)) order.push(g);
  else
    order[order.length - 1] = {
      rPr: last.rPr,
      text: last.text + g.text,
      item: g.item,
      fresh: !kept,
      whole: null,
      index: last.index ?? g.index,
    };
}

/** One kept segment: an atom once, or a run's kept characters in the group of its run. */
function keep(
  p: Para,
  order: (Group | Item)[],
  seen: Set<number>,
  s: Extract<Seg, { k: "keep" }>,
): void {
  const x = p.items[s.item];
  if (x === undefined) return;
  if (x.kind === "atom") {
    if (!seen.has(s.item)) order.push(x);
    seen.add(s.item);
    return;
  }
  const whole = s.from === 0 && s.to === x.text.length ? s.item : null;
  const text = x.text.slice(s.from, s.to);
  grow(order, { rPr: proofed(x.rPr), text, item: s.item, fresh: false, whole, index: x.index });
}

/** The items of the groups: a run kept whole as it was, the others written from their properties. */
function itemsOf(p: Para, order: readonly (Group | Item)[]): Item[] {
  const items: Item[] = [];
  for (const x of order) {
    if (!("fresh" in x)) items.push(x);
    else if (x.whole !== null)
      items.push(
        p.items[x.whole] ?? { kind: "run", rPr: x.rPr, text: x.text, raw: null, index: x.index },
      );
    else if (x.text !== "") items.push(...withBreaks(p.pfx, x.rPr, x.text, x.index));
  }
  return items;
}

/** The paragraph with the regions written into its runs; regions are sorted, do not overlap, and spare atoms. */
export function rewriteRuns(p: Para, regions: readonly Region[], marksOf: MarksOf): Para {
  if (regions.length === 0) return p;
  const seen = new Set<number>();
  const order: (Group | Item)[] = [];
  for (const s of segments(p, regions)) {
    if (s.k === "keep") keep(p, order, seen, s);
    else {
      const rPr = rPrFor(p, s, marksOf);
      grow(order, { rPr, text: s.text, item: null, fresh: true, whole: null, index: null });
    }
  }
  const items = itemsOf(p, order);
  const end = items.some((x) => x.kind === "run") || p.end !== null ? p.end : lastRunEnd(p);
  return { ...p, items, end };
}

/** A run's text with each ↵ written as an a:br in the run's look, as the line view prints a break. */
export function withBreaks(
  pfx: string,
  rPr: El | null,
  text: string,
  index: number | null,
): Item[] {
  const parts = text.split("↵");
  const out: Item[] = [];
  parts.forEach((t, k) => {
    if (k > 0) {
      const [before, after] = [`<${pfx}br>`, `</${pfx}br>`];
      out.push({
        kind: "atom",
        what: "break",
        text: "↵",
        raw: rPr === null ? `<${pfx}br/>` : `${before}${writeEl(rPr)}${after}`,
        index: null,
        props: { rPr, before, after },
      });
    }
    if (t !== "") out.push({ kind: "run", rPr, text: t, raw: null, index: k === 0 ? index : null });
  });
  return out;
}

/** A paragraph left with no run keeps an end mark in the look of its last run, as PowerPoint writes one (inferred). */
function lastRunEnd(p: Para): El | null {
  const last = [...p.items].reverse().find((x) => x.kind === "run");
  if (last?.kind !== "run" || last.rPr === null) return null;
  const rPr = proofed(last.rPr);
  return rPr === null ? null : unlinked({ ...rPr, qname: `${p.pfx}endParaRPr` });
}

/** The words a region set inserts and deletes, as the receipt counts them. */
export function wordCounts(
  before: string,
  regions: readonly Region[],
): { inserted: number; deleted: number } {
  let inserted = 0;
  let deleted = 0;
  for (const r of regions) {
    inserted += words(r.text).length;
    deleted += words(before.slice(r.from, r.to)).length;
  }
  return { inserted, deleted };
}
