// A workbook's lines as its folder writes them, each with its name: the address of its cells, or what it is and the
// address, "looks:Hires!A1:E1". A sheet's name holds no ":", so no name is two lines'.
import {
  besideLines,
  chartsLayout,
  looksLayout,
  noteText,
  rulesOf,
  sheetLinesOf,
  bookText,
  namesText,
  type LooksLayout,
  type SheetLayout,
} from "@agentic-office/service/ao/xlsx";
import type { SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import type { WorkbookLayout } from "@agentic-office/service/folder/xlsx";
import { parseA1, type Area } from "@agentic-office/types";
import { addressOf, cellSaid, cellsSaid } from "./address.ts";
import { sentence } from "./said.ts";
import type { BookLine, BookPart } from "./types.ts";

/** A line with the cells it is about as numbers. */
export interface Named extends BookLine {
  readonly areas: readonly Area[];
}
/** A line with where it stands in the folder's files. */
export interface Laid extends Named {
  readonly file: "book.md" | "names.md" | "format.md" | "charts.md" | "sheet";
  /** Its place in the file, from 0. */
  readonly at: number;
  /** The key its file's layout has it by; "" for one that no save changes. */
  readonly key: string;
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

interface SheetLines {
  readonly lines: readonly Laid[];
  readonly said: readonly string[];
}
const LINES = new WeakMap<SheetLayout, SheetLines>();
/** A sheet's lines of cells, and what its `#` lines say of it. */
export function sheetLines(layout: SheetLayout): SheetLines {
  const lines = LINES.get(layout) ?? linesOfSheet(layout);
  LINES.set(layout, lines);
  return lines;
}

function linesOfSheet(layout: SheetLayout): SheetLines {
  const { name } = layout;
  const lines: Laid[] = [];
  const said: string[] = [];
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
    } else if (at > 0 && text.startsWith("# ")) said.push(sentence(text.slice(2)));
  }
  return { lines, said };
}

const areasIn = (range: string): Area[] =>
  range.split(" ").flatMap((r) => {
    const p = parseA1(r);
    return p.ok ? [p.range] : [];
  });

/** Names given in the order of their lines: a second line of one name is "rules:Hires!B2:B9#2". */
function naming(): (part: BookPart, sheet: string, range: string) => string {
  const count = new Map<string, number>();
  return (part, sheet, range) => {
    const name = `${part}:${addressOf(sheet, range)}`;
    const nth = (count.get(name) ?? 0) + 1;
    count.set(name, nth);
    return nth === 1 ? name : `${name}#${nth}`;
  };
}

function ruleLines(model: WorkbookModel, sheets: readonly SheetModel[] = model.sheets): Named[] {
  const name = naming();
  return rulesOf(model, sheets).map(({ sheet, text, areas }) => {
    const [first] = areas;
    // A line of many rules is named by the first of their cells.
    const range = areas.length > 1 && !text.includes(areas.map(cellsSaid).join(" ")) && first !== undefined ? cellsSaid(first) : areas.map(cellsSaid).join(" ");
    return { line: name("rules", sheet, range), part: "rules", text, sheet, cells: range === "" ? null : areas.map(cellsSaid).join(" "), areas };
  });
}

/** The lines of format.md: each look, the widths and heights, and each rule. */
function lookLines(model: WorkbookModel, looks: LooksLayout, sheets: readonly SheetModel[] = model.sheets): Laid[] {
  const texts = looks.text.split("\n");
  const heads = new Map(texts.flatMap((t, k) => (t.startsWith("## ") ? [[t.slice(3), k] as const] : [])));
  const after = new Map<string, number>();
  const rules = ruleLines(model, sheets).map((r): Laid => {
    const at = texts.indexOf(r.text, after.get(r.sheet ?? "") ?? heads.get(r.sheet ?? "") ?? 0);
    after.set(r.sheet ?? "", at + 1);
    return { ...r, file: "format.md", at, key: "" };
  });
  const name = naming();
  const own = [...looks.lines.values()].map((l): Laid => {
    const areas = areasIn(l.range);
    const cells = areas.length === 0 ? null : areas.map(cellsSaid).join(" ");
    return { line: name("looks", l.sheet, l.range), part: "looks", text: texts[l.line - 1] ?? "", sheet: l.sheet, cells, file: "format.md", at: l.line - 1, key: l.key, areas };
  });
  return [...own, ...rules].toSorted((a, b) => a.at - b.at);
}

function chartLines(charts: WorkbookLayout["charts"]): Laid[] {
  return [...charts.lines.values()].map((c) => {
    const on = /\bat ([A-Z]+\d+(?::[A-Z]+\d+)?)/u.exec(c.text)?.[1] ?? null;
    return { line: `charts:${addressOf(c.sheet, String(c.n))}`, part: "charts", text: c.text, sheet: c.sheet, cells: on, file: "charts.md", at: c.line - 1, key: c.key, areas: on === null ? [] : areasIn(on) };
  });
}

/** The sheets' own lines, in the order of their tabs. */
export function bookLines(model: WorkbookModel): Laid[] {
  const texts = bookText("", sheetLinesOf(model)).split("\n");
  return model.sheets.map((s, k) => {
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

/** A sheet's comments and links. */
const notesOn = (sheet: SheetModel): Named[] =>
  besideLines(sheet).flatMap((e) =>
    e.kind === "note" ? [{ line: nameOf(sheet.name, e), part: "cells" as const, text: noteText(e), sheet: sheet.name, cells: cellSaid(e.row, e.col), areas: [areaOf(e)] }] : [],
  );

/** The lines beside those of cells and looks, which a comparison of two books reads each for itself. */
export const linesBeside = (model: WorkbookModel): readonly Named[] => [
  ...bookLines(model),
  ...model.sheets.flatMap(notesOn),
  ...ruleLines(model),
  ...chartLines(chartsLayout(model)),
  ...nameLines(model),
];

export interface Lines {
  readonly lines: readonly Laid[];
  /** What ao says of each sheet, by its name. */
  readonly said: ReadonlyMap<string, readonly string[]>;
}

/**
 * What linesOf gives of one sheet, and of its lines of cells at least those about an area; what is said of the others all
 * the same.
 */
export function linesIn(layout: WorkbookLayout, sheet: SheetModel, area: Area | null): Lines {
  const { model } = layout;
  const cells = model.sheets.map((s) => {
    const [first, last] = s !== sheet ? [1, 0] : area === null ? [1, Infinity] : [area.top, area.bottom];
    return [s, sheetLines(layout.part(s, first, last))] as const;
  });
  return {
    lines: [...bookLines(model), ...cells.flatMap(([s, c]) => (s === sheet ? c.lines : [])), ...lookLines(model, looksLayout(model, [sheet]), [sheet]), ...chartLines(layout.charts)],
    said: new Map(cells.map(([s, c]) => [s.name, c.said])),
  };
}

/** Every line of a workbook's folder: its sheets', the cells of each, their looks, rules and charts, and its names. */
export function linesOf(layout: WorkbookLayout): Lines {
  const { model } = layout;
  const cells = [...layout.sheets.values()].map((l) => [l.name, sheetLines(l)] as const);
  return {
    lines: [
      ...bookLines(model),
      ...cells.flatMap(([, c]) => c.lines),
      ...lookLines(model, layout.looks),
      ...chartLines(layout.charts),
      ...nameLines(model),
    ],
    said: new Map(cells.map(([name, c]) => [name, c.said])),
  };
}
