// The changes of what stands beside a workbook's cells, in the words ao's folder has for them: looks, widths, hidden
// lines, merged cells, filters, rules, comments, links, tables, names, charts and the sheets' own lines.
import { itemOf, type BookDiff, type BookThings, type SheetDiff, type ThingsDiff } from "@agentic-office/service/core/book-pairs";
import type { ChartModel, ConditionalFormat, DefinedName, Hyperlink, Note, SheetModel, TableModel, Validation, WorkbookModel } from "@agentic-office/service/core/sml";
import { cellKey, lookOf, PLAIN, validationWords } from "@agentic-office/service/ao/xlsx";
import { columnLetters, formatA1, quoteSheet, type Area } from "@agentic-office/types";
import { colsText, rowsText, sheetLine } from "./lines.ts";
import type { BookChange, BookPart } from "../book/types.ts";

export interface Told {
  readonly item: string;
  readonly change: Omit<BookChange, "id">;
}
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
const tableSaid = ({ s }: Side, t: TableModel): Said => ({ cells: a1(t.range), text: `table ${t.name}: ${quoteSheet(s.name)}!${a1(t.range)}` });
const nameSaid = (n: DefinedName): Said => ({ cells: null, text: `${n.name}: ${n.formula}` });
const chartSaid = (c: ChartModel): Said => ({
  cells: null,
  text: [`chart ${c.n}: ${c.kind ?? c.plots.join(", ")}`, ...(c.title === null ? [] : [`title ${JSON.stringify(c.title)}`]), ...c.series.map((x) => `${x.name === null ? "" : `${x.name}: `}${x.values ?? ""}${x.categories === null ? "" : ` by ${x.categories}`}`)].join(" · "),
});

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

  #sizes(): Told[] {
    const { widths, heights, hidden } = this.#t;
    const line = (kind: "widths" | "heights", was: string, now: string): Told[] => {
      const [old, is] = [`looks:${quoteSheet(this.#old.s.name)}!${kind}`, `looks:${quoteSheet(this.#now.s.name)}!${kind}`];
      return this.#told(itemOf.thing(this.#s, kind, 0), "looks", "looks:", { cells: null, text: `${kind}: ${was}` }, { cells: null, text: `${kind}: ${now}` }, { kind: "format", line: is, oldLine: old });
    };
    const height = (h: number | null): string => (h === null ? "fit" : size(h));
    const lines = (axis: "rows" | "cols"): Told[] => {
      const name = axis === "rows" ? rowsText : colsText;
      const out: { first: number; last: number; old: number; oldLast: number; is: boolean }[] = [];
      for (const l of hidden[axis]) {
        const last = out.at(-1);
        if (last !== undefined && last.last === l.now - 1 && last.oldLast === l.old - 1 && last.is === l.is) [last.last, last.oldLast] = [l.now, l.old];
        else out.push({ first: l.now, last: l.now, old: l.old, oldLast: l.old, is: l.is });
      }
      return out.flatMap((r) => {
        const [was, now] = [name(r.old, r.oldLast), name(r.first, r.last)];
        return this.#told(itemOf.thing(this.#s, `hidden ${axis}`, r.first), "looks", "looks:", { cells: was, text: `${was}: ${r.is ? "shown" : "hidden"}` }, { cells: now, text: `${now}: ${r.is ? "hidden" : "shown"}` }, { kind: "format" });
      });
    };
    return [
      ...(widths.length === 0 ? [] : line("widths", runs(widths.map((w) => ({ n: w.old, is: w.was })), lettered, size), runs(widths.map((w) => ({ n: w.now, is: w.is })), lettered, size))),
      ...(heights.length === 0 ? [] : line("heights", runs(heights.map((h) => ({ n: h.old, is: h.was })), numbered, height), runs(heights.map((h) => ({ n: h.now, is: h.is })), numbered, height))),
      ...lines("cols"),
      ...lines("rows"),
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
      ...this.#each(t.tables, "tables", "names", "names:", tableSaid),
      ...this.#each(t.charts, "charts", "charts", "charts:", (_, c) => chartSaid(c)),
    ];
  }
}

/** The sheets' own lines: a new name, whether it is hidden, its panes, the way its pages lie; and those that stand elsewhere. */
function sheetsTold(d: BookDiff, t: BookThings): Told[] {
  const own = d.sheetsKept.flatMap((s): Told[] => {
    const things = t.sheets.get(s);
    const isRenamed = s.old.name !== s.now.name;
    const made = (item: string, was: string, now: string): Told => ({
      item,
      change: { kind: isRenamed ? "text" : "format", part: "sheets", line: s.now.name, oldLine: s.old.name, sheet: s.now.name, cells: null, oldCells: null, was, now, held: [], holds: [] },
    });
    return [
      ...(isRenamed ? [made(itemOf.renamed(s), s.old.name, s.now.name)] : []),
      ...(things?.shown == null ? [] : [{ ...made(itemOf.thing(s, "shown", 0), sheetLine(d.old, s.old), sheetLine(d.now, s.now)) }].map((x) => ({ ...x, change: { ...x.change, kind: "format" as const } }))),
    ];
  });
  const places = t.places.map(({ sheet: s, old, now }): Told => ({
    item: itemOf.thing(s, "place", 0),
    change: { kind: "moved", part: "sheets", line: s.now.name, oldLine: s.old.name, sheet: s.now.name, cells: null, oldCells: null, was: `${old + 1}. ${s.old.name}`, now: `${now + 1}. ${s.now.name}`, held: [], holds: [] },
  }));
  return [...own, ...places];
}

/** Every change beside the cells: of the book itself, and by sheet. */
export function thingsTold(d: BookDiff, t: BookThings): { readonly book: readonly Told[]; readonly bySheet: ReadonlyMap<SheetDiff, readonly Told[]> } {
  const names = t.names.map((n, k): Told => {
    const [was, now] = [n.old === null ? null : nameSaid(n.old), n.now === null ? null : nameSaid(n.now)];
    const line = (x: DefinedName | null): string | null => (x === null ? null : `names:${x.name}`);
    return {
      item: itemOf.name(k),
      change: { kind: was === null ? "added" : now === null ? "removed" : "text", part: "names", line: line(n.now) ?? line(n.old) ?? "", oldLine: line(n.old), sheet: null, cells: null, oldCells: null, was: was?.text ?? null, now: now?.text ?? null, held: [], holds: [], ...(n.grew === true ? { followed: true as const } : {}) },
    };
  });
  return { book: [...sheetsTold(d, t), ...names], bySheet: new Map([...t.sheets].map(([s, x]) => [s, new SheetThings(d, s, x).all()])) };
}
