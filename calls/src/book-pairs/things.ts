// The changes of what stands beside a workbook's cells, in the words ao's folder has for them: looks, widths, hidden
// lines, merged cells, filters, rules, comments, links, tables, names, charts and the sheets' own lines.
import { itemOf, type BookDiff, type BookThings, type HiddenDiff, type LineDiff, type PivotFacts, type SheetDiff, type ThingsDiff } from "@agentic-office/service/core/book-pairs";
import type { ChartModel, ConditionalFormat, DefinedName, Hyperlink, Note, SheetModel, TableModel, Validation, WorkbookModel } from "@agentic-office/service/core/sml";
import { cellKey, chartsLayout, lookOf, nameLine, PLAIN, tableLine, validationWords } from "@agentic-office/service/ao/xlsx";
import { columnLetters, formatA1, quoteSheet, type Area } from "@agentic-office/types";
import { addressOf, colsText, lineShowing, rowsText, sheetLine } from "./lines.ts";
import type { BookChange, BookPart } from "../book/types.ts";

export interface Told {
  readonly item: string;
  readonly change: Omit<BookChange, "id">;
}
/** The word of the line of the sheet that a file opens on. */
const OPENS = "opens here";

interface Side {
  readonly m: WorkbookModel;
  readonly s: SheetModel;
}
/** What one side says of a thing: its cells and its text; null where that side has it not. */
interface Said {
  readonly cells: string | null;
  readonly text: string;
}

const a1 = (a: Area): string => formatA1(a, null);
const areas = (of: readonly Area[]): string => of.map(a1).join(" ");
const flat = (s: string): string => s.replace(/\r\n?|\n/gu, "\\n");

const coloursSaid = (c: ConditionalFormat): Said => ({ cells: areas(c.at), text: `conditional ${areas(c.at)}: ${c.summary.trim() || "a rule of its own"}` });
const listSaid = ({ m, s }: Side, v: Validation): Said => ({ cells: areas(v.at), text: `validation ${areas(v.at)}: ${validationWords(m, s, v)?.trim() ?? v.type}` });
const notesSaid = (notes: readonly Note[]): Said | null => {
  const [first] = notes;
  if (first === undefined) return null;
  const at = cellKey(first.at.row, first.at.col);
  return { cells: at, text: notes.map((n) => `note on ${at}${n.author.trim() === "" ? "" : ` by ${n.author.trim()}`}: ${flat(n.text)}`).join("\n") };
};
const linkSaid = (h: Hyperlink): Said => ({ cells: a1(h.at), text: `link on ${a1(h.at)}: ${h.external ? h.target : `#${h.target.replace(/^#/u, "")}`}` });
const tableSaid = ({ s }: Side, t: TableModel): Said => ({ cells: a1(t.range), text: tableLine(s, t) });
const charts = new WeakMap<WorkbookModel, ReturnType<typeof chartsLayout>>();
/** A chart's line, as `read` has it. */
function chartSaid({ m, s }: Side, c: ChartModel): Said {
  const all = charts.get(m) ?? chartsLayout(m);
  charts.set(m, all);
  const line = [...all.lines.values()].find((l) => l.sheet === s.name && l.n === c.n);
  return { cells: null, text: line?.text ?? `${c.n}. ${c.kind ?? c.plots.join(", ")}` };
}

/** Lines of one kind that follow one another with the same said of them, as "A 24 · B:D 12". */
function runs<T>(lines: readonly { readonly n: number; readonly is: T }[], name: (first: number, last: number) => string, says: (is: T) => string): string {
  const out: { first: number; last: number; text: string }[] = [];
  for (const { n, is } of lines) {
    const [last, text] = [out.at(-1), says(is)];
    if (last !== undefined && last.last === n - 1 && last.text === text) last.last = n;
    else out.push({ first: n, last: n, text });
  }
  return out.map((r) => `${name(r.first, r.last)} ${r.text}`).join(" · ");
}
const numbered = (first: number, last: number): string => (first === last ? String(first) : `${first}:${last}`);
const lettered = (first: number, last: number): string => (first === last ? columnLetters(first) : `${columnLetters(first)}:${columnLetters(last)}`);
const size = (n: number): string => String(Math.round(n * 100) / 100);

class SheetThings {
  readonly #old: Side;
  readonly #now: Side;
  readonly #s: SheetDiff;
  readonly #t: ThingsDiff;

  constructor(d: BookDiff, s: SheetDiff, t: ThingsDiff) {
    [this.#old, this.#now] = [{ m: d.old, s: s.old }, { m: d.now, s: s.now }];
    [this.#s, this.#t] = [s, t];
  }

  /** One thing, by what each side says; `name` is what its line begins with, "looks:". */
  #told(item: string, part: BookPart, name: string, was: Said | null, now: Said | null, more: Partial<Told["change"]> = {}): Told[] {
    const [a, b] = [was, now].map((x, k) => {
      const s = (k === 0 ? this.#old : this.#now).s;
      return x === null ? null : `${name}${quoteSheet(s.name)}${x.cells === null ? "" : `!${x.cells}`}`;
    });
    if (was === null && now === null) return [];
    const kind = was === null ? "added" : now === null ? "removed" : "text";
    return [{ item, change: { kind, part, line: b ?? a ?? "", oldLine: a ?? null, sheet: (now === null ? this.#old : this.#now).s.name, cells: (now ?? was)?.cells ?? null, oldCells: was?.cells ?? null, was: was?.text ?? null, now: now?.text ?? null, held: [], holds: [], ...more } }];
  }

  #each<T>(list: readonly { readonly old: T | null; readonly now: T | null; readonly grew?: true }[], kind: string, part: BookPart, name: string, says: (of: Side, x: T) => Said): Told[] {
    return list.flatMap((x, k) =>
      this.#told(itemOf.thing(this.#s, kind, k), part, name, x.old === null ? null : says(this.#old, x.old), x.now === null ? null : says(this.#now, x.now), x.grew === true ? { followed: true } : {}),
    );
  }

  #looks(): Told[] {
    const words = ({ m }: Side, xf: Parameters<typeof lookOf>[1]): string => lookOf(m.styles, xf)?.words.join(" · ") || PLAIN;
    return this.#t.looks.flatMap((l, k) =>
      this.#told(itemOf.thing(this.#s, "looks", k), "looks", "looks:", { cells: a1(l.old), text: `${a1(l.old)}: ${words(this.#old, l.was)}` }, { cells: a1(l.now), text: `${a1(l.now)}: ${words(this.#now, l.is)}` }, { kind: "format" }),
    );
  }

  /** The widths of the columns and the heights of the rows on one line each, and a line for every run of them hidden or shown. */
  #sizes(): Told[] {
    const { widths, heights, hidden } = this.#t;
    const line = <T>(kind: "widths" | "heights", name: (first: number, last: number) => string, lines: readonly LineDiff<T>[], says: (size: T) => string): Told[] => {
      if (lines.length === 0) return [];
      const text = (of: "old" | "now"): string =>
        `${kind}: ${runs(lines.map((l) => ({ n: l[of], is: of === "old" ? l.was : l.is })), name, says)}`;
      const at = (s: SheetModel): string => `looks:${quoteSheet(s.name)}!${kind}`;
      return this.#told(itemOf.thing(this.#s, kind, 0), "looks", "looks:", { cells: null, text: text("old") }, { cells: null, text: text("now") }, { kind: "format", line: at(this.#now.s), oldLine: at(this.#old.s) });
    };
    const height = (h: number | null): string => (h === null ? "fit" : size(h));
    const shown = (kind: string, name: (first: number, last: number) => string, lines: readonly HiddenDiff[]): Told[] =>
      lines.flatMap((l, k) => {
        const [was, now] = [name(l.old, l.old + l.count - 1), name(l.now, l.now + l.count - 1)];
        return this.#told(itemOf.thing(this.#s, kind, k), "looks", "looks:", { cells: was, text: `${was}: ${l.hidden ? "shown" : "hidden"}` }, { cells: now, text: `${now}: ${l.hidden ? "hidden" : "shown"}` }, { kind: "format" });
      });
    return [
      ...line("widths", lettered, widths, size),
      ...line("heights", numbered, heights, height),
      ...shown("hidden-cols", colsText, hidden.cols),
      ...shown("hidden-rows", rowsText, hidden.rows),
    ];
  }

  all(): Told[] {
    const t = this.#t;
    const area = (word: string) => (_: Side, a: Area): Said => ({ cells: a1(a), text: `${a1(a)}: ${word}` });
    const notes = t.notes.flatMap((n, k) => this.#told(itemOf.thing(this.#s, "notes", k), "cells", "note:", notesSaid(n.old), notesSaid(n.now)));
    return [
      ...notes,
      ...this.#each(t.links, "links", "cells", "link:", (_, h) => linkSaid(h)),
      ...this.#looks(),
      ...this.#sizes(),
      ...this.#each(t.merges, "merges", "looks", "looks:", area("merged")),
      ...this.#each(t.filter === null ? [] : [t.filter], "filter", "looks", "looks:", area("filter")),
      ...this.#each(t.colours, "colours", "rules", "rules:", (_, c) => coloursSaid(c)),
      ...this.#each(t.lists, "lists", "rules", "rules:", listSaid),
      // A table's name is the book's, as a defined name is.
      ...t.tables.flatMap((x, k) => {
        const line = (of: TableModel | null): string | null => (of === null ? null : `names:${of.name}`);
        const [was, now] = [x.old === null ? null : tableSaid(this.#old, x.old), x.now === null ? null : tableSaid(this.#now, x.now)];
        return this.#told(itemOf.thing(this.#s, "tables", k), "names", "names:", was, now, { line: line(x.now) ?? line(x.old) ?? "", oldLine: line(x.old), sheet: null, cells: null, oldCells: null, ...(x.grew === true ? { followed: true as const } : {}) });
      }),
      ...t.charts.flatMap((c, k) => {
        const at = (side: Side, x: ChartModel): string => `charts:${quoteSheet(side.s.name)}!${x.n}`;
        const lines = { ...(c.old === null ? {} : { oldLine: at(this.#old, c.old) }), line: c.now === null ? (c.old === null ? "" : at(this.#old, c.old)) : at(this.#now, c.now) };
        return this.#told(itemOf.thing(this.#s, "charts", k), "charts", "charts:", c.old === null ? null : chartSaid(this.#old, c.old), c.now === null ? null : chartSaid(this.#now, c.now), lines);
      }),
    ];
  }
}

/** The sheets' own lines, those that stand elsewhere, and the one the file opens on. */
function sheetsTold(d: BookDiff, t: BookThings, news: ReadonlyMap<SheetModel, Told>): Told[] {
  const base = { part: "sheets" as const, cells: null, oldCells: null, held: [], holds: [] };
  const kept = new Map(d.sheetsKept.map((s) => [s.now, s]));
  const own = d.now.sheets.flatMap((sheet): Told[] => {
    const [s, isNew] = [kept.get(sheet), news.get(sheet)];
    if (s === undefined) return isNew === undefined ? [] : [isNew];
    const shown = t.sheets.get(s)?.shown ?? [];
    if (s.old.name === s.now.name && shown.length === 0) return [];
    // Titles and a print area that only went along with the lines they name.
    const follows = s.old.name === s.now.name && shown.every((x) => x.grew === true) ? { followed: true as const } : {};
    return [{ item: itemOf.sheet(s), change: { ...base, kind: "text", line: s.now.name, oldLine: s.old.name, sheet: s.now.name, was: sheetLine(d.old, s.old), now: sheetLine(d.now, s.now), ...follows } }];
  });
  const places = t.places.map(({ sheet: s, old, now }): Told => ({
    item: itemOf.thing(s, "place", 0),
    change: { ...base, kind: "moved", line: s.now.name, oldLine: s.old.name, sheet: s.now.name, was: `${old + 1}. ${s.old.name}`, now: `${now + 1}. ${s.now.name}` },
  }));
  if (t.opens === null) return [...own, ...places];
  const { old, now } = t.opens;
  return [...own, ...places, { item: itemOf.opens, change: { ...base, kind: "text", line: now.name, oldLine: old.name, sheet: now.name, was: `${old.name} · ${OPENS}`, now: `${now.name} · ${OPENS}` } }];
}

/** Every change beside the cells: of the sheets, `news` those that are new among them, of the names, and by sheet. */
export function thingsTold(d: BookDiff, t: BookThings, news: ReadonlyMap<SheetModel, Told>): { readonly sheets: readonly Told[]; readonly names: readonly Told[]; readonly bySheet: ReadonlyMap<SheetDiff, readonly Told[]> } {
  const pivots = t.pivots.flatMap((p, k): Told[] => {
    const said = (m: WorkbookModel, x: PivotFacts | null): { readonly line: string; readonly sheet: string; readonly cells: string; readonly text: string } | null => {
      const on = (a: PivotFacts["at"] | null): string | null => { const s = m.sheets.find((q) => q.key === a?.sheet); return a === null || s === undefined ? null : addressOf(s, a1(a.range)); };
      const s = m.sheets.find((q) => q.key === x?.at.sheet);
      const at = on(x?.at ?? null);
      return x === null || s === undefined || at === null ? null : { line: lineShowing(m, s, x.at.range.top, x.at.range.left), sheet: s.name, cells: a1(x.at.range), text: `pivot table on ${at} counts ${on(x.counts) ?? "cells outside the workbook"}` };
    };
    const [was, now] = [said(d.old, p.old), said(d.now, p.now)];
    const is = now ?? was;
    return is === null ? [] : [{ item: itemOf.pivot(k), change: { kind: was === null ? "added" : now === null ? "removed" : "text", part: "cells", line: is.line, oldLine: was?.line ?? null, sheet: is.sheet, cells: is.cells, oldCells: was?.cells ?? null, was: was?.text ?? null, now: now?.text ?? null, held: [], holds: [] } }];
  });
  const names = t.names.map((n, k): Told => {
    const [was, now] = [n.old, n.now].map((x, side) => (x === null ? null : { text: nameLine(side === 0 ? d.old : d.now, x) }));
    const line = (x: DefinedName | null): string | null => {
      const on = x === null || x.scope === null ? undefined : (x === n.old ? d.old : d.now).sheets.find((s) => s.key === x.scope);
      return x === null ? null : `names:${on === undefined ? x.name : `${quoteSheet(on.name)}!${x.name}`}`;
    };
    return {
      item: itemOf.name(k),
      change: { kind: was == null ? "added" : now == null ? "removed" : "text", part: "names", line: line(n.now) ?? line(n.old) ?? "", oldLine: line(n.old), sheet: null, cells: null, oldCells: null, was: was?.text ?? null, now: now?.text ?? null, held: [], holds: [], ...(n.grew === true ? { followed: true as const } : {}) },
    };
  });
  return { sheets: sheetsTold(d, t, news), names: [...pivots, ...names], bySheet: new Map([...t.sheets].map(([s, x]) => [s, new SheetThings(d, s, x).all()])) };
}
