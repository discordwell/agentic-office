// Which running heads and feet (strands.ts) each section of the Word file shows, and where a section must end for them:
// Word shows one header and one footer on all pages of a section, but for its first page and, in the whole file, its
// even ones, which may have their own. Pages in one section are read as the slots that leave the fewest of their
// heads out and put the fewest where the PDF has none; a new section starts where the heads change for good, a
// chapter's name or a count that starts again, and only at a page the PDF starts afresh.
import type { Strand } from "./strands.ts";

/** The strands a section shows on its pages, on its first one and on its even ones, null where those are as the others. */
export interface Slots {
  readonly usual: readonly Strand[];
  readonly first: readonly Strand[] | null;
  readonly even: readonly Strand[] | null;
}

/** Pages of one section, by their place in the PDF from 1, and what stands at their heads and feet. */
export interface HeadRun {
  readonly pages: readonly number[];
  readonly slots: Slots;
}

export const NO_HEADS: Slots = { usual: [], first: null, even: null };

/** What each fault weighs: a page's head left out, one put where the PDF has none, and a set-up a person must see through. */
const [LOST, EXTRA, SECTION, FIRST, EVEN] = [3, 1, 2, 0.5, 1];

/** Whether two strands stand at one place, where a page can show only one of them. */
function clash(a: Strand, b: Strand): boolean {
  if (a.side !== b.side || Math.abs(a.off - b.off) > 0.8 * Math.max(a.face.size, b.face.size)) return false;
  return a.span[0] < b.span[1] && b.span[0] < a.span[1];
}

const on = (s: Strand, pages: ReadonlySet<number>): number => [...s.pages.keys()].filter((p) => pages.has(p)).length;

/** The strands that pages of one kind show, and the weight of what that leaves out or adds. */
function chosen(pages: readonly number[], strands: readonly Strand[]): { shown: Strand[]; cost: number } {
  const shown: Strand[] = [];
  let cost = 0;
  const own = new Set(pages);
  const counted = strands.map((s) => ({ s, there: on(s, own) })).filter((c) => c.there > 0);
  for (const { s, there } of counted.sort((a, b) => b.there - a.there)) {
    const extra = EXTRA * (pages.length - there);
    if (LOST * there > extra && !shown.some((o) => clash(o, s))) {
      shown.push(s);
      cost += extra;
    } else cost += LOST * there;
  }
  return { shown, cost };
}

/** The one count of pages the pages' numbers keep, as "ahead|form"; a count that would start under 0 is none. */
function countOf(pages: readonly number[], strands: readonly Strand[]): string | null {
  const by = new Map<string, number>();
  const own = new Set(pages);
  for (const s of strands)
    if (s.number !== null && (pages[0] ?? 1) + s.number.from >= 0) {
      const key = keyOf(s) ?? "";
      by.set(key, (by.get(key) ?? 0) + on(s, own));
    }
  return [...by].sort((a, b) => b[1] - a[1]).find(([, n]) => n > 0)?.[0] ?? null;
}

const keyOf = (s: Strand): string | null => (s.number === null ? null : `${s.number.from}|${s.number.roman ?? ""}`);

/** The slots that suit pages set as one section best, and their weight. */
function slotsFor(pages: readonly number[], strands: readonly Strand[]): { slots: Slots; cost: number } {
  const count = countOf(pages, strands);
  const own = new Set(pages);
  const able = strands.filter((s) => s.number === null || keyOf(s) === count);
  const out = strands.filter((s) => !able.includes(s)).reduce((n, s) => n + LOST * on(s, own), 0);
  const from = Number(count?.split("|")[0] ?? 0);
  const [head, ...rest] = pages;
  let best: { slots: Slots; cost: number } | null = null;
  for (const [alone, sides] of [[false, false], [true, false], [false, true], [true, true]] as const) {
    if (alone && rest.length === 0) continue;
    const others = alone ? rest : pages;
    const even = sides ? others.filter((p) => (p + from) % 2 === 0) : [];
    const odd = sides ? others.filter((p) => (p + from) % 2 !== 0) : others;
    if (sides && (even.length === 0 || odd.length === 0)) continue;
    const [u, f, e] = [chosen(odd, able), alone ? chosen([head ?? 1], able) : null, sides ? chosen(even, able) : null];
    const cost = out + u.cost + (f === null ? 0 : f.cost + FIRST) + (e === null ? 0 : e.cost + EVEN);
    if (best === null || cost < best.cost) best = { cost, slots: { usual: u.shown, first: f?.shown ?? null, even: e?.shown ?? null } };
  }
  return best ?? { slots: NO_HEADS, cost: 0 };
}

/** The strands of a page, as a key. */
const headsOn = (page: number, strands: readonly Strand[]): string =>
  strands.flatMap((s, k) => (s.pages.has(page) ? [k] : [])).join(",");

/** `pages` of one size in as few sections as their heads need, a new one only at a page of `fresh`. */
export function headRuns(pages: readonly number[], fresh: ReadonlySet<number>, strands: readonly Strand[]): HeadRun[] {
  const key = pages.map((p) => headsOn(p, strands));
  const cuts = pages.flatMap((p, k) => (k > 0 && fresh.has(p) && (key[k] !== key[k - 1] || key[k + 1] !== key[k]) ? [k] : []));
  interface Way {
    readonly cost: number;
    readonly runs: readonly HeadRun[];
  }
  const best = new Map<number, Way>([[0, { cost: 0, runs: [] }]]);
  for (const end of [...cuts, pages.length]) {
    let way: Way | null = null;
    for (const [from, before] of best) {
      const own = pages.slice(from, end);
      const { slots, cost } = slotsFor(own, strands);
      const total = before.cost + cost + (from === 0 ? 0 : SECTION);
      if (way === null || total < way.cost) way = { cost: total, runs: [...before.runs, { pages: own, slots }] };
    }
    if (way !== null) best.set(end, way);
  }
  return [...(best.get(pages.length)?.runs ?? [])];
}

/** What a page of a run shows. */
export function shownOn(run: HeadRun, page: number): readonly Strand[] {
  const { usual, first, even } = run.slots;
  if (first !== null && page === run.pages[0]) return first;
  const from = usual.concat(even ?? []).find((s) => s.number !== null)?.number?.from ?? 0;
  return even !== null && (page + from) % 2 === 0 ? even : usual;
}
