// A workbook's lines as its folder writes them, each with its name: the address of its cells, or what it is and the
// address, "looks:Hires!A1:E1". A sheet's name holds no ":", so no name is two lines'.
import { besideLines, bookText, namesText, rulesLayout, sheetFacts, type LooksLayout, type SheetLayout } from "@agentic-office/service/ao/xlsx";
import type { SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import type { WorkbookLayout } from "@agentic-office/service/folder/xlsx";
import { parseA1, type Area } from "@agentic-office/types";
import { addressOf, cellSaid, cellsSaid } from "./address.ts";
import { sentence } from "./said.ts";
import type { BookLine, BookPart } from "./types.ts";

/** A line with where it stands in the folder's files, and the cells it is about as numbers. */
export interface Laid extends BookLine {
  readonly file: "book.md" | "names.md" | "format.md" | "charts.md" | "sheet";
  /** Its place in the file, from 0. */
  readonly at: number;
  /** The key its file's layout has it by; "" for one that no save changes. */
  readonly key: string;
  readonly areas: readonly Area[];
}

export type Placed = SheetLayout["entries"] extends ReadonlyMap<string, infer P> ? P : never;

const HEAD = /^## ([A-Z]+\d+:[A-Z]+\d+): /u;

/** The cells an entry of a sheet's file stands for. */
export function areaOf(e: Placed): Area {
  switch (e.kind) {
    case "range":
      return e.area;
    case "row":
      return { top: e.row, bottom: e.row, left: e.left, right: e.left + Math.max(0, e.cells.length - 1) };
    default:
      return { top: e.row, bottom: e.row, left: e.col, right: e.col };
  }
}

/** The name of an entry's line. */
function nameOf(sheet: string, e: Placed): string {
  if (e.kind === "row") return addressOf(sheet, `${e.row}:${e.row}`);
  if (e.kind === "note") return `${e.link === true ? "link" : "note"}:${addressOf(sheet, cellSaid(e.row, e.col))}`;
  return addressOf(sheet, cellsSaid(areaOf(e)));
}

/** A sheet's lines of cells. */
function sheetLines(layout: SheetLayout): Laid[] {
  const { name } = layout;
  const lines: Laid[] = [];
  const entries = new Map([...layout.entries.values()].map((e) => [e.line, e] as const));
  const blocks = new Map(layout.blocks.map((b) => [cellsSaid(b), b] as const));
  let right = 0;
  for (const [at, text] of layout.text.replace(/\n$/u, "").split("\n").entries()) {
    const e = entries.get(at + 1);
    const base = { part: "cells" as const, text, sheet: name, file: "sheet" as const, at };
    if (e !== undefined) {
      // A row's line shows no empty cell at its end, and is about them all the same.
      const own = areaOf(e);
      const area = e.kind === "row" ? { ...own, right: Math.max(right, own.right) } : own;
      lines.push({ ...base, line: nameOf(name, e), cells: cellsSaid(area), key: e.key, areas: [area] });
      continue;
    }
    const head = HEAD.exec(text)?.[1];
    const block = head === undefined ? undefined : blocks.get(head);
    if (head !== undefined && block !== undefined) {
      right = block.right;
      lines.push({ ...base, line: `list:${addressOf(name, head)}`, cells: head, key: "", areas: [block] });
    }
  }
  return lines;
}

/** The lines of a sheet's comments and links, which `sheetLines` has among its cells. */
const besideIn = (sheet: SheetModel): Laid[] =>
  besideLines(sheet).map(({ text, entry }, at) => {
    const area = areaOf(entry);
    return { line: nameOf(sheet.name, entry), part: "cells", text, sheet: sheet.name, cells: cellsSaid(area), file: "sheet", at, key: entry.key, areas: [area] };
  });

const areasIn = (range: string): Area[] =>
  range.split(" ").flatMap((r) => {
    const p = parseA1(r);
    return p.ok ? [p.range] : [];
  });

/** The lines of format.md: each look, the widths and heights, and each rule. */
function lookLines(looks: LooksLayout): Laid[] {
  const texts = looks.text.split("\n");
  const count = new Map<string, number>();
  const line = (part: BookPart, sheet: string, range: string, n: number, key: string, areas: readonly Area[]): Laid => {
    const name = `${part}:${addressOf(sheet, range)}`;
    const nth = (count.get(name) ?? 0) + 1;
    count.set(name, nth);
    const cells = areas.length === 0 ? null : areas.map(cellsSaid).join(" ");
    return { line: nth === 1 ? name : `${name}#${nth}`, part, text: texts[n - 1] ?? "", sheet, cells, file: "format.md", at: n - 1, key, areas };
  };
  return [
    ...[...looks.lines.values()].map((l) => line("looks", l.sheet, l.range, l.line, l.key, areasIn(l.range))),
    ...looks.rules.map((r) => line("rules", r.sheet, r.areas.map(cellsSaid).join(" "), r.line, "", r.areas)),
    ...looks.many.map((m) => {
      const areas = m.rules.flatMap((r) => r.areas);
      return line("rules", m.sheet, areas[0] === undefined ? "" : cellsSaid(areas[0]), m.line, "", areas);
    }),
  ].toSorted((a, b) => a.at - b.at);
}

function chartLines(layout: WorkbookLayout): Laid[] {
  return [...layout.charts.lines.values()].map((c) => {
    const on = /\bat ([A-Z]+\d+(?::[A-Z]+\d+)?)/u.exec(c.text)?.[1] ?? null;
    return { line: `charts:${addressOf(c.sheet, String(c.n))}`, part: "charts", text: c.text, sheet: c.sheet, cells: on, file: "charts.md", at: c.line - 1, key: c.key, areas: on === null ? [] : areasIn(on) };
  });
}

function bookLines(layout: WorkbookLayout): Laid[] {
  const texts = bookText("", layout.book).split("\n");
  return layout.model.sheets.map((s, k) => {
    const at = texts.findIndex((t) => t.startsWith(`${k + 1}. `));
    return { line: s.name, part: "sheets", text: texts[at] ?? "", sheet: s.name, cells: null, file: "book.md", at, key: String(k + 1), areas: [] };
  });
}

function nameLines(model: WorkbookModel): Laid[] {
  return namesText(model)
    .split("\n")
    .flatMap((text, at) => {
      // A name of one sheet alone may be another sheet's too: "Rate (on Hires)".
      const [, name, on] = /^(?:table )?([^\s:]+)(?: \(on (.+?)\))?(?: \(hidden\))?: /u.exec(text) ?? [];
      if (text.startsWith("#") || name === undefined) return [];
      return [{ line: `names:${on === undefined ? name : addressOf(on, name)}`, part: "names" as const, text, sheet: null, cells: null, file: "names.md" as const, at, key: "", areas: [] }];
    });
}

/** Every line in the order of the book: each sheet's place, their cells, the looks, rules and charts, and the names. */
export const linesOf = (layout: WorkbookLayout): Laid[] => [
  ...bookLines(layout),
  ...[...layout.sheets.values()].flatMap(sheetLines),
  ...lookLines(layout.looks),
  ...chartLines(layout),
  ...nameLines(layout.model),
];

/** Those that say nothing of a cell's value or look, in the same order. */
export const linesBeside = (layout: WorkbookLayout): Laid[] => [
  ...bookLines(layout),
  ...layout.model.sheets.flatMap(besideIn),
  ...lookLines(rulesLayout(layout.model)),
  ...chartLines(layout),
  ...nameLines(layout.model),
];

/** What ao says of each sheet, by its name. */
export const saidOf = ({ model, sheets }: WorkbookLayout): ReadonlyMap<string, readonly string[]> =>
  new Map([...sheets.values()].flatMap((l) => model.sheets.filter((s) => s.name === l.name).map((s) => [s.name, sheetFacts(l, s).map((t) => sentence(t.slice(2)))] as const)));
