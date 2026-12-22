// A PDF's text units cut into list items and paragraphs. A line starts an item where its marker (markers.ts) is no
// word of it: a sign only lists use, a structure tag that says so, the number before it or after it in one form at the
// same place, words that hang under the item's own, or a gap as wide as a tab after it. A number, a letter or a dash
// with none of these is words, as "14. Mai", "(c) 2031" and "A. Hobb" are; an "o" is a word of some languages besides,
// so its line was started by hand too, the one before ended short. A dash alone, set in under an item, is an inner
// list's one item. A paragraph set where an item's words stand is the item's own second one, and one that goes on at
// the next page's top is the rest of the item.
import type { TextLine } from "../../core/pdf/read/index.ts";
import { roomFor } from "./breaks.ts";
import type { LanedUnit } from "./lanes.ts";
import { LETTER, markerOf, type Marker, type Value } from "./markers.ts";
import type { Unit } from "./read.ts";

/** Two places are one within this many points. */
const NEAR = 3.5;
const near = (a: number, b: number): boolean => Math.abs(a - b) <= NEAR;
const sizeOf = (l: TextLine): number => l.spans[0]?.size ?? 10;

/** Months as the languages that write a day "14." name them: a date, no item. */
const MONTH =
  /^(?:januar|jänner|februar|märz|marts|mars|april|mai|maj|juni|juli|august|september|oktober|november|dezember|december|desember|ledna|února|března|dubna|května|června|července|srpna|září|října|listopadu|prosince|\p{L}+kuuta|(?:jan|feb|mär|apr|jun|jul|aug|sept?|okt|nov|dez|des)\.)(?!\p{L})/iu;

interface Candidate {
  readonly unit: LanedUnit;
  /** The line's place in its unit. */
  readonly j: number;
  readonly line: TextLine;
  readonly marker: Marker;
}

/** What two markers of one form may count, where the second is one more than the first. */
const steps = (a: Marker, b: Marker): readonly Value[] => {
  const [m, n] = [a.mark, b.mark];
  if (m.k !== "number" || n.k !== "number" || m.before !== n.before || m.after !== n.after) return [];
  return n.values.filter((v) => m.values.some((w) => w.style === v.style && w.value + 1 === v.value));
};

/** Whether two markers stand at one place, by where they start or where their words do. */
const level = (a: Marker, b: Marker): boolean => near(a.x0, b.x0) || near(a.at, b.at);

/** Whether the lines after an item's first hang under its words, not under its marker. */
function hangs(c: Candidate): boolean {
  const next = c.unit.lines[c.j + 1];
  return next !== undefined && Math.abs(next.rect.x0 - c.marker.at) <= 1.5 && c.marker.at - c.marker.x0 > 4;
}

/** The marker of the item whose last line stands right before `line`, among those found so far; null for none. */
function itemOver(line: TextLine, before: ReadonlyMap<TextLine, TextLine>, found: ReadonlyMap<TextLine, Marker>): Marker | null {
  const rest: TextLine[] = [];
  for (let l = before.get(line); l !== undefined; l = before.get(l)) {
    const marker = found.get(l);
    if (marker !== undefined) return rest.every((r) => near(r.rect.x0, marker.at)) ? marker : null;
    rest.push(l);
  }
  return null;
}

/**
 * The candidates whose markers are no words. `amongOf`: the lines a unit's stand among; `before`: the line read before
 * each.
 */
function markersOf(
  all: readonly Candidate[],
  amongOf: (u: LanedUnit) => readonly TextLine[],
  before: ReadonlyMap<TextLine, TextLine>,
): Map<TextLine, Marker> {
  const out = new Map<TextLine, Marker>();
  const number = all.filter((c) => c.marker.mark.k === "number");
  const counted = new Set<Candidate>();
  number.forEach((c, k) => {
    const next = number.slice(k + 1, k + 40).find((n) => level(c.marker, n.marker) && n.unit.page <= c.unit.page + 1);
    if (next === undefined || steps(c.marker, next.marker).length === 0) return;
    counted.add(c).add(next);
  });
  all.forEach((c, k) => {
    const { marker, unit, j, line } = c;
    const said = unit.tag === "LI" || unit.tag === "LBody";
    const words = line.text.slice(marker.cut);
    const wide = marker.at - marker.x1 > 0.7 * sizeOf(line);
    // Inside a run of text a number starts a line by chance: there only its neighbours prove it.
    const starts = j === 0 || unit.kind === "list_item" || out.has(unit.lines[j - 1] as TextLine);
    const twin = [all[k - 1], all[k + 1]].some(
      (o) => o !== undefined && o.marker.text === marker.text && level(o.marker, marker) && Math.abs(o.unit.page - unit.page) <= 1,
    );
    const word = marker.mark.k === "number" ? MONTH.test(words) && marker.mark.after === "." : false;
    const proved = marker.mark.k === "number" ? counted.has(c) : twin;
    // Whether the line was started by hand: the one before it had room for its first word.
    const began = (last: TextLine | undefined, edge = (l: TextLine): number => edgeOf(l, amongOf(unit))): boolean =>
      last === undefined || roomFor(last, line, edge(last));
    // A dash set in from the words of the item over it, or under them on a line of its own: an inner list of one item.
    const inner = (): boolean => {
      const over = marker.mark.k === "bullet" ? itemOver(line, before, out) : null;
      if (over === null) return false;
      const right = Math.max(...amongOf(unit).map((l) => l.rect.x1));
      return marker.x0 > over.at + NEAR || (near(marker.x0, over.at) && over.at - over.x0 > 4 && began(before.get(line), () => right));
    };
    if (marker.text === LETTER && !marker.sure) {
      if ((began(unit.lines[j - 1]) || hangs(c)) && (twin || said || hangs(c) || wide)) out.set(line, marker);
    } else if (marker.sure || (!word && (proved || (starts && (said || hangs(c) || wide)) || inner()))) out.set(line, marker);
  });
  return out;
}

/** The right edge the lines near one start reach among those over and under it. */
function edgeOf(line: TextLine, among: readonly TextLine[]): number {
  return Math.max(...among.filter((l) => near(l.rect.x0, line.rect.x0)).map((l) => l.rect.x1), line.rect.x1);
}

/** One text unit cut where an item starts, and where a line ended short under an item goes back to the margin. */
function cutUnit(u: LanedUnit, markers: ReadonlyMap<TextLine, Marker>, among: readonly TextLine[]): Unit[] {
  const out: { k: "item" | "text"; lines: TextLine[]; marker: Marker | null }[] = [];
  u.lines.forEach((line, j) => {
    const marker = markers.get(line) ?? null;
    const cur = out.at(-1);
    const before = u.lines[j - 1];
    const back =
      cur?.k === "item" && cur.marker !== null && before !== undefined && !near(line.rect.x0, cur.marker.at) && roomFor(before, line, edgeOf(before, among));
    if (marker !== null) out.push({ k: "item", lines: [line], marker });
    else if (cur === undefined || back) out.push({ k: "text", lines: [line], marker: null });
    else cur.lines.push(line);
  });
  return out.map((o) => ({ ...o, page: u.page, tag: u.tag, table: u.table, lane: u.lane, among: u.among, under: null }));
}

/**
 * The text units as items and paragraphs: a paragraph after an item, set where the item's words stand and not at the
 * margin, is `under` it.
 */
export function itemized(raw: readonly LanedUnit[]): Unit[] {
  const all = raw.flatMap((unit) =>
    unit.k !== "text"
      ? []
      : unit.lines.flatMap((line, j): Candidate[] => {
          const marker = line.dir === 0 ? markerOf(line, unit.apart.get(line)) : null;
          return marker === null ? [] : [{ unit, j, line, marker }];
        }),
  );
  const pages = new Map<number, TextLine[]>();
  for (const u of raw) if (u.lane === null) pages.set(u.page, [...(pages.get(u.page) ?? []), ...u.lines]);
  /** The lines a unit's stand among: its column's, or those across its page. */
  const amongOf = (u: LanedUnit): readonly TextLine[] => (u.lane === null ? (pages.get(u.page) ?? []) : u.among);
  const read = raw.flatMap((u) => (u.k === "text" ? u.lines : []));
  const before = new Map(read.slice(1).map((l, k) => [l, read[k] as TextLine] as const));
  const markers = markersOf(all, amongOf, before);
  const out: Unit[] = [];
  let item: Marker | null = null;
  for (const u of raw) {
    const cut = u.k === "text" ? cutUnit(u, markers, amongOf(u)) : [{ ...u, k: u.k, marker: null, under: null }];
    for (const c of cut) {
      const start = c.lines[0]?.rect.x0 ?? 0;
      const under = c.k === "text" && item !== null && item.at - item.x0 > 4 && near(start, item.at) ? item : null;
      out.push({ k: c.k, page: c.page, lines: c.lines, marker: c.marker, tag: c.tag, table: c.table, lane: c.lane, among: c.among, under });
      if (c.k === "item") item = c.marker;
      else if (under === null) item = null;
    }
  }
  return out;
}
