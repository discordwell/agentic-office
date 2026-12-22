// What a save that puts pages into a file does to the lines that run in its margins: a page put in gets those of the
// page beside it, with its own number, where it prints none itself; and the numbers of the file's other pages go on. An
// entry of a contents list whose page has another number now is named, as nothing here changes the page's own text.
import { tableCells, type PdfModel } from "../read/index.ts";
import { isPageNumber } from "../read/kinds.ts";
import { runningLines, type RunLine } from "./lines.ts";
import { counted, figureAt } from "./numbers.ts";

/** A page of the file as it is now: the number it had before the save, or null for one put in. */
export interface ListedNow {
  readonly own: number | null;
}
/** A running line as a page is to print it: each part's words now. */
export interface RunText {
  readonly line: RunLine;
  /** The page, by its place in the model, that prints the line and has its fonts. */
  readonly from: number;
  readonly texts: readonly string[];
}
export interface RunPage {
  /** From 1. */
  readonly page: number;
  /** Lines the page prints already, whose numbers change. */
  readonly recounted: readonly RunText[];
  /** Lines it is given. */
  readonly given: readonly RunText[];
}
/** An entry of a contents list on a page, from 1, and the number of its page as it says it and as it is. */
export interface StaleEntry {
  readonly page: number;
  readonly title: string;
  readonly says: number;
  readonly is: number;
}
/** A page put in, from 1, that a contents list on a page has no entry for. */
export interface MissingEntry {
  readonly page: number;
  readonly of: number;
  /** Its heading, or null for a page with none yet, and the number the list would give it. */
  readonly title: string | null;
  readonly number: number;
  /** The entry it goes under; null for the first. */
  readonly under: string | null;
}
export interface RunPlan {
  readonly pages: readonly RunPage[];
  /** The pages put in that print a page number of their own, which stays, with it. */
  readonly keeps: readonly { readonly page: number; readonly text: string }[];
  readonly stale: readonly StaleEntry[];
  readonly missing: readonly MissingEntry[];
}

/** The page number a page put in prints itself, at its top or foot; null for none. */
function ownNumber(model: PdfModel, index: number): string | null {
  const page = model.pages[index];
  const stamp = page?.stamps.find((s) => /\d/u.test(s.text) && s.at !== "centre" && !s.at.startsWith("middle"));
  return stamp?.text ?? page?.blocks.find((b) => b.kind === "page_number" && isPageNumber(b.text))?.text ?? null;
}

const wordsOf = (l: RunLine): string => l.parts.map((p) => p.text).join(" ");

/** The line's parts with their figures that count pages as they are now. */
function textsNow(l: RunLine, now: { readonly page: number; readonly total: number }): string[] {
  let k = 0;
  return l.parts.map((p) => {
    const at = (slot: number | null): number | null => (slot === null ? null : slot - k);
    const slots = { page: at(l.slots.page), total: at(l.slots.total) };
    k += (p.text.match(/\d+/gu) ?? []).length;
    return counted(p.text, slots, now);
  });
}

/** Whether two pages print their numbers as high and at other sides, as facing pages do. */
const facing = (a: readonly RunLine[], b: readonly RunLine[]): boolean => {
  const at = (l: RunLine): number => l.parts[0]?.x0 ?? 0;
  return a.some((l) => b.some((m) => l.slots.page !== null && m.slots.page !== null && l.row === m.row && Math.abs(l.base - m.base) < 3 && Math.abs(at(l) - at(m)) > 72));
};

interface Numbered {
  /** How far the page's printed number is from its place in the file as it was: pages of one run of numbers share it. */
  readonly off: number;
  readonly page: number;
}

/** The file's pages after the save, and what each is numbered. */
class Pages {
  private readonly own: ReadonlyMap<number, number>;
  private readonly lines: ReadonlyMap<number, readonly RunLine[]>;
  private readonly offs: readonly (number | null)[];
  private readonly had = new Map<number, number>();
  private readonly now = new Map<number, number>();
  /** How many more pages are counted than were. */
  private readonly more: number;
  private readonly before: number;
  readonly numbers: readonly (Numbered | null)[];

  /** `kept`: the pages put in, by their place, that are numbered by themselves. */
  constructor(listed: readonly ListedNow[], own: ReadonlyMap<number, number>, lines: ReadonlyMap<number, readonly RunLine[]>, kept: ReadonlySet<number>, before: number) {
    [this.own, this.lines, this.before, this.more] = [own, lines, before, listed.length - kept.size - before];
    this.offs = this.offsets();
    const first = new Map<number, number>();
    this.offs.forEach((off, was) => {
      if (off === null) return;
      if (!first.has(off)) first.set(off, was + off);
      this.had.set(off, (this.had.get(off) ?? 0) + 1);
    });
    this.numbers = listed.map((l, k) => {
      const from = l.own ?? own.get(this.beside(k)[0] ?? this.nearest(k, -1) ?? this.nearest(k, 1) ?? -1);
      const off = kept.has(k) || from === undefined ? null : (this.offs[from] ?? null);
      if (off === null) return null;
      const n = this.now.get(off) ?? 0;
      this.now.set(off, n + 1);
      return { off, page: (first.get(off) ?? 1) + n };
    });
  }

  /** For each page of the file as it was, from 1; one that prints no number is counted with the next that does. */
  private offsets(): (number | null)[] {
    const printed = new Map<number, number>();
    for (const [k, ls] of this.lines)
      for (const l of ls) if (l.slots.page !== null) printed.set(this.own.get(k) ?? 0, figureAt(wordsOf(l), l.slots.page) - (this.own.get(k) ?? 0));
    const offs = Array<number | null>(this.before + 1).fill(null);
    let next: number | null = null;
    for (let was = this.before; was >= 1; was--) {
      next = printed.get(was) ?? next;
      offs[was] = next !== null && was + next >= 1 ? next : null;
    }
    for (let was = 1; was <= this.before; was++) offs[was] ??= offs[was - 1] ?? null;
    return offs;
  }

  private nearest(k: number, step: 1 | -1): number | null {
    const all = [...this.own.keys()].filter((i) => (i - k) * step > 0);
    return all.length === 0 ? null : all.reduce((a, b) => (Math.abs(b - k) < Math.abs(a - k) ? b : a));
  }
  /** The pages whose lines a page put in at `k` may take, the likest first: before it, or after where that has none. */
  private beside(k: number): number[] {
    const near = ([-1, 1] as const).map((step) => {
      const one = this.nearest(k, step);
      const two = one === null ? null : this.nearest(one, step);
      return one !== null && this.lines.has(one) ? [one, two].flatMap((i) => (i !== null && this.lines.has(i) ? [i] : [])) : [];
    });
    return [0, 1].flatMap((n) => near.flatMap((at) => at[n] ?? []));
  }

  /** The page whose lines the page put in at `k` takes: of facing pages one whose number is as even, or as odd. */
  like(k: number): number | null {
    const near = this.beside(k);
    const [first, ...others] = near;
    if (first === undefined) return null;
    const lines = (i: number): readonly RunLine[] => this.lines.get(i) ?? [];
    if (!others.some((i) => facing(lines(first), lines(i)))) return first;
    const printed = (i: number): number => (this.own.get(i) ?? 0) + (this.offs[this.own.get(i) ?? 0] ?? 0);
    return near.find((i) => printed(i) % 2 === (this.numbers[k]?.page ?? 0) % 2) ?? first;
  }

  /** The words of a line on the page at `k`. */
  texts(l: RunLine, k: number): string[] {
    const at = this.numbers[k];
    if (at == null) return l.parts.map((p) => p.text);
    const all = l.slots.total === null ? 0 : figureAt(wordsOf(l), l.slots.total);
    const more = all === this.before ? this.more : (this.now.get(at.off) ?? 0) - (this.had.get(at.off) ?? 0);
    return textsNow(l, { page: at.page, total: all + more });
  }
  /** The number a page of the file's had, and has. */
  moved(k: number): { readonly was: number; readonly is: number } {
    const was = this.own.get(k) ?? 0;
    const off = this.offs[was] ?? null;
    return off === null ? { was, is: k + 1 } : { was: was + off, is: this.numbers[k]?.page ?? k + 1 };
  }
}

const ENTRY = /^(.*?\p{L}.*?)[\s.…·_]*[\s.…·_](\d{1,4})$/u;
const titled = (s: string): string => s.toLowerCase().replace(/[^\p{L}\d]+/gu, " ").trim();

/** What a page prints, line by line, a table's rows each as one. */
function rowsOn(model: PdfModel, k: number): string[] {
  const page = model.pages[k];
  if (page === undefined) return [];
  const text = (n: number): string => page.lines[n]?.text.trim() ?? "";
  return page.blocks.flatMap((b) => (b.kind === "table" ? tableCells(page.lines, b.lines).map((row) => row.flat().map(text).join(" ")) : b.lines.map(text)));
}

/** The entries of contents lists, each with the number its page, the one whose heading it names, has now. */
function entriesOf(model: PdfModel, pages: Pages, own: ReadonlyMap<number, number>): StaleEntry[] {
  const heads = new Map<string, number[]>();
  for (const k of own.keys())
    for (const b of model.pages[k]?.blocks ?? []) if (b.kind === "heading") heads.set(titled(b.text), [...(heads.get(titled(b.text)) ?? []), k]);
  return [...own.keys()].flatMap((k) =>
    rowsOn(model, k).flatMap((l) => {
      const [, title, figure] = ENTRY.exec(l) ?? [];
      if (title === undefined || figure === undefined) return [];
      const to = heads.get(titled(title))?.map((i) => pages.moved(i)).find((m) => m.was === Number(figure));
      return to === undefined ? [] : [{ page: k + 1, title: title.trim(), says: to.was, is: to.is }];
    }),
  );
}

/** The fewest entries a contents list has. */
const LIST = 2;
/** The pages put in, of those that stand together the first, that the file's contents lists do not name. */
function missingEntries(model: PdfModel, pages: Pages, listed: readonly ListedNow[], entries: readonly StaleEntry[]): MissingEntry[] {
  const lists = [...Map.groupBy(entries, (e) => e.page)].filter(([, es]) => es.length >= LIST);
  const first = listed.flatMap((l, k) => (l.own === null && listed[k - 1]?.own !== null ? [k] : []));
  return lists.flatMap(([page, es]) =>
    first.flatMap((k): MissingEntry[] => {
      const title = model.pages[k]?.blocks.find((b) => b.kind === "heading")?.text.trim() ?? null;
      const says = rowsOn(model, page - 1).map((l) => titled(ENTRY.exec(l)?.[1] ?? l));
      if (title !== null && says.includes(titled(title))) return [];
      const number = pages.numbers[k]?.page ?? k + 1;
      const under = es.filter((e) => e.is < number).at(-1)?.title ?? null;
      return [{ page, of: k + 1, title, number, under }];
    }),
  );
}

/** `listed`: the file's pages as they are now, in `model`; `before`: how many it had. */
export function planRunning(model: PdfModel, listed: readonly ListedNow[], before: number): RunPlan {
  const own = new Map(listed.flatMap((l, k) => (l.own === null ? [] : [[k, l.own] as const])));
  if (own.size === listed.length) return { pages: [], keeps: [], stale: [], missing: [] };
  const lines = runningLines(model, own, before);
  const keeps = listed.flatMap((l, k) => {
    const text = l.own === null && lines.size > 0 ? ownNumber(model, k) : null;
    return text === null ? [] : [{ page: k + 1, text }];
  });
  const kept = new Set(keeps.map((x) => x.page - 1));
  const at = new Pages(listed, own, lines, kept, before);
  const pages = listed.flatMap((l, k): RunPage[] => {
    if (l.own !== null) {
      const now = (lines.get(k) ?? []).map((line) => ({ line, from: k, texts: at.texts(line, k) }));
      const recounted = now.filter((t) => t.texts.some((x, i) => x !== t.line.parts[i]?.text));
      return recounted.length === 0 ? [] : [{ page: k + 1, recounted, given: [] }];
    }
    const from = kept.has(k) ? null : at.like(k);
    if (from === null) return [];
    return [{ page: k + 1, recounted: [], given: (lines.get(from) ?? []).map((line) => ({ line, from, texts: at.texts(line, k) })) }];
  });
  const entries = entriesOf(model, at, own);
  return { pages, keeps, stale: entries.filter((e) => e.is !== e.says), missing: missingEntries(model, at, listed, entries) };
}
