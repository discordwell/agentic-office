// Formulas that read other workbooks are worked out from the values this file remembers of them, as Excel works them out
// while the other file is not open: the engine is handed the remembered cells as sheets of their own, and the formula
// with their names in the place of [1]Rates. A cell the file has no value for was empty when Excel worked out a formula
// that reads it; one a formula written now reads is not known to be, and that formula is refused or left as it is.
import type { RangeAt, SheetKey, XfIndex } from "@agentic-office/types";
import { tokenizeFormula, type CellText, type Prefix, type SheetNames, type Target } from "../formula/index.ts";
import { cellsOfRows, type CellModel, type LinkedSheet, type SheetModel, type WorkbookModel } from "../sml/index.ts";

interface Handed {
  readonly sheets: readonly SheetModel[];
  /** The name each remembered sheet goes by, by its workbook's number and its place there. */
  readonly named: ReadonlyMap<string, string>;
}
const HANDED = new WeakMap<WorkbookModel["links"], Handed>();

function sheetOf(from: LinkedSheet, like: SheetModel, key: SheetKey, name: string): SheetModel {
  const rows = new Map<number, CellModel[]>();
  for (const [at, value] of from.cells) {
    if (value === null) continue;
    const [row = 0, col = 0] = at.split(",").map(Number);
    const cell: CellModel = { at: { sheet: key, row, col }, input: value, cached: value, xf: 0 as XfIndex, formula: null, cm: null, vm: null, rich: false, role: "own", inRow: { start: 0, end: 0 } };
    const on = rows.get(row);
    if (on === undefined) rows.set(row, [cell]);
    else on.push(cell);
  }
  const cells = cellsOfRows(new Map([...rows].sort(([a], [b]) => a - b).map(([n, own]) => [n, own.sort((a, b) => a.at.col - b.at.col)] as const)));
  const nothing = { rows: new Map(), cols: new Map(), merges: [], tables: [], validations: [], conditional: [], hyperlinks: [], notes: [], ext: [], charts: [], breaks: [], autoFilter: null, frozen: null };
  const all = [...rows.values()].flat().map((c) => c.at);
  const used = all.reduce<RangeAt | null>((u, { row, col }) => ({ sheet: key, top: Math.min(u?.top ?? row, row), bottom: Math.max(u?.bottom ?? row, row), left: Math.min(u?.left ?? col, col), right: Math.max(u?.right ?? col, col) }), null);
  return { ...like, ...nothing, key, name, part: null, kind: "worksheet", state: "visible", used, cells };
}

/** The remembered sheets as the engine is handed them. */
export function handedSheets(model: WorkbookModel): Handed {
  const had = HANDED.get(model.links);
  if (had !== undefined) return had;
  const [like] = model.sheets;
  const taken = new Set(model.sheets.map((s) => s.name.toLowerCase()));
  let key = Math.max(0, ...model.sheets.map((s) => Number(s.key)));
  const [sheets, named]: [SheetModel[], Map<string, string>] = [[], new Map()];
  for (const [b, book] of model.links.entries())
    for (const [k, sheet] of book.sheets.entries()) {
      if (like === undefined) continue;
      let name = `Linked${b + 1}_${k + 1}`;
      while (taken.has(name.toLowerCase())) name += "_";
      named.set(`${b + 1}:${k}`, name);
      sheets.push(sheetOf(sheet, like, ++key as SheetKey, name));
    }
  const out = { sheets, named };
  HANDED.set(model.links, out);
  return out;
}

/** The sheets of a workbook by name, and those it remembers of others by the names the engine knows them by. */
export function withLinked(model: WorkbookModel): SheetNames {
  const keys = new Map([...model.sheets, ...(model.links.length === 0 ? [] : handedSheets(model).sheets)].map((s) => [s.name.toLowerCase(), s.key] as const));
  return { key: (name) => keys.get(name.toLowerCase()) ?? null };
}

/** The number of the workbook a prefix names, as "[1]"; null for one written another way. */
const numberOf = (book: string): number | null => {
  const n = /^\[(\d+)\]$/u.exec(book)?.[1];
  return n === undefined ? null : Number(n);
};

const at = (c: CellText): string => `${c.row.n},${c.col.n}`;

/** The number a formula gives a workbook, "[1]", or its file's name, "[Rates.xlsx]"; null for one the file has no link to. */
export function linkNumber(model: WorkbookModel, book: string): number | null {
  const n = numberOf(book);
  if (n !== null) return n >= 1 && n <= model.links.length ? n : null;
  const name = book.slice(1, -1).toLowerCase();
  const k = model.links.findIndex((l) => l.target !== null && fileName(l.target).toLowerCase() === name);
  return k < 0 ? null : k + 1;
}

/** The file's own name in a link's address. */
export function fileName(target: string): string {
  const last = target.split(/[\\/]/u).at(-1) ?? target;
  try {
    return decodeURIComponent(last);
  } catch {
    return last;
  }
}

/** Whether a formula reads a cell of another workbook that the file has no value for, which may be empty there. */
export function forgets(model: WorkbookModel, stored: string): boolean {
  const t = tokenizeFormula(stored);
  return t.ok && t.tokens.list.some((k) => k.kind === "ref" && k.prefix?.book != null && !remembers(model, k.prefix, k.target));
}

export function remembers(model: WorkbookModel, p: Prefix, t: Target): boolean {
  const n = p.book === null ? null : numberOf(p.book);
  const book = n === null ? undefined : model.links[n - 1];
  if (book === undefined || p.last !== null) return false;
  if (t.kind === "name") return book.names.has(t.name.toLowerCase());
  const sheet = book.sheets.find((s) => s.name.toLowerCase() === p.first?.toLowerCase());
  return sheet !== undefined && isRemembered(sheet, t);
}

/** Whether the file remembers what a reference names: the cell; of several, one of them at least. */
function isRemembered({ cells }: LinkedSheet, t: Target): boolean {
  if (t.kind === "cell") return cells.has(at(t.a));
  const [rows, cols] = t.kind === "area" ? [[t.a.row.n, t.b.row.n], [t.a.col.n, t.b.col.n]] : t.kind === "rows" ? [[t.a.n, t.b.n], [1, Infinity]] : t.kind === "cols" ? [[1, Infinity], [t.a.n, t.b.n]] : [[0, 0], [0, 0]];
  const within = (n: number | undefined, [a = 0, b = 0]: readonly number[] | undefined = []): boolean => n !== undefined && n >= Math.min(a, b) && n <= Math.max(a, b);
  return cells.keys().some((k) => {
    const [row, col] = k.split(",").map(Number);
    return within(row, rows) && within(col, cols);
  });
}

/**
 * What the engine reads in the place of a reference into another workbook: `on`: the name of its sheet there. Its name's
 * own formula, with the workbook's number in it, for a name. Null where the file does not remember it.
 */
export function linkedRef(model: WorkbookModel, p: Prefix, t: Target): { readonly on: string } | { readonly formula: string } | null {
  const n = p.book === null ? null : numberOf(p.book);
  const book = n === null ? undefined : model.links[n - 1];
  if (n === null || book === undefined || p.last !== null) return null;
  if (t.kind === "name") {
    const formula = book.names.get(t.name.toLowerCase());
    // As the other workbook has it: Rates!$B$2, 'Day rates'!$B$2.
    const own = formula === undefined ? null : /^(?:'((?:[^']|'')+)'|([^'!()+*/&,]+))!(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)$/u.exec(formula);
    return own === null ? null : { formula: `'[${n}]${own[1] ?? own[2] ?? ""}'!${own[3] ?? ""}` };
  }
  const k = book.sheets.findIndex((s) => s.name.toLowerCase() === p.first?.toLowerCase());
  const sheet = book.sheets[k];
  const on = handedSheets(model).named.get(`${n}:${k}`);
  return sheet === undefined || on === undefined || sheet.cells.size === 0 ? null : { on };
}
