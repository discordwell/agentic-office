// A new column whose heading names one column of the list it reads, and whose formulas read another: "Due" over
// `=Hire!C4`, where C holds the rate and D what is due. A script counts columns by hand and is one off, and each figure
// looks like one of its kind. A sum by a test takes its column knowingly, as the pro-rated one for a "Quantity"; so may
// a single cell. A lookup, and a list that copies another column of the same table under its right name, do not.
import { columnLetters, formatA1, type CellAt, type RangeAt } from "@agentic-office/types";
import { childrenOf, inner, literalValue, Places, type CallNode } from "../../core/calc/index.ts";
import { functionName, type FormulaNode, type Tokens } from "../../core/formula/index.ts";
import { regionsOf } from "../../core/regions/index.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { treesIn } from "./book-lookups.ts";
import { cut, type Finding } from "./things.ts";

/** A heading that says how, and not of what: a "Total" may add up any column. */
const ANY = /^(?:(?:sub)?total|sum|count|number|amount|value|average|mean|share|%|no\.?|date|name|notes?|gesamt|summe|anzahl|betrag|wert|sum|antall|beløp|total\p{L}*|montant|nombre|importe)$/iu;
const LETTERS = 3;
/** The most words of a heading that names a column and does not explain it. */
const SHORT = 4;

interface Table {
  readonly sheet: SheetModel;
  readonly head: number;
  readonly first: number;
  readonly last: number;
  readonly left: number;
  readonly right: number;
}
function tablesOf(model: WorkbookModel): Table[] {
  return model.sheets.flatMap((sheet) =>
    sheet.kind !== "worksheet" ? [] : regionsOf(sheet, model).flatMap((r): Table[] => (r.headerRow === null || r.source === "form" ? [] : [{ sheet, head: r.headerRow, first: r.data.first, last: r.data.last, left: r.range.left, right: r.range.right }])),
  );
}
const spaced = (t: string): string => t.replace(/\s+/gu, " ").trim();
function headAt({ sheet, head }: Table, col: number): string {
  const c = sheet.cells.get(head, col);
  return c?.input.kind === "text" && c.formula === null ? spaced(c.input.s) : "";
}

/** Whether a column's formulas read the sheet `by`: it is filled from there, and can be read by nothing on it without a circle. */
function isFilledFrom({ sheet, first, last }: Table, col: number, by: SheetModel): boolean {
  const name = by.name.replaceAll("'", "''").toLowerCase();
  for (let row = first; row <= last; row++) {
    const f = sheet.cells.get(row, col)?.formula?.stored.toLowerCase() ?? "";
    if (f.includes(`${name}!`) || f.includes(`${name}'!`)) return true;
  }
  return false;
}

/** The one column that a formula brings its value from: a cell read as it is, or what a lookup or a sum by a test gives. */
function columnRead(root: FormulaNode, t: Tokens, at: CellAt, places: Places): { readonly range: RangeAt; readonly col: number } | null {
  const whole = inner(root);
  const only = (n: FormulaNode | null | undefined): { readonly range: RangeAt; readonly col: number } | null => {
    const range = n == null ? null : places.range(inner(n), t, at);
    return range === null || range.left !== range.right ? null : { range, col: range.left };
  };
  if (whole.kind !== "call") return only(whole);
  const { args } = whole as CallNode;
  switch (functionName(whole.name)) {
    case "IFERROR":
    case "IFNA":
      return args[0] == null ? null : columnRead(args[0], t, at, places);
    case "VLOOKUP": {
      const range = args[1] == null ? null : places.range(inner(args[1]), t, at);
      const n = args[2] == null ? null : literalValue(inner(args[2]), t);
      return range === null || n?.kind !== "number" ? null : { range, col: range.left + n.n - 1 };
    }
    case "INDEX":
      return childrenOf(whole).length < 2 ? null : only(args[0]);
    case "XLOOKUP":
      return only(args[2]);
    default:
      return null;
  }
}

interface Read {
  readonly cell: CellModel;
  readonly cells: readonly CellModel[];
  readonly own: string;
  readonly reads: string;
  readonly here: Table;
  readonly from: Table;
  readonly col: number;
  /** The column of that heading; the same as it reads where all is right. */
  readonly right: number;
  /** Whether it reads a cell as it is, and looks nothing up. */
  readonly plain: boolean;
}

/** The columns of a workbook that read another than their heading names, a line for each. `cellsOn` says cells as a person does. */
export function otherColumns(model: WorkbookModel, isNew: (c: CellModel) => boolean, cellsOn: (sheet: string, cells: readonly CellAt[]) => string): Finding[] {
  const tables = tablesOf(model);
  if (tables.length < 2) return [];
  const places = new Places(model);
  const by = Map.groupBy(tables, (x) => x.sheet.key);
  const at = (sheet: SheetModel["key"], row: number, col: number): Table | undefined => by.get(sheet)?.find((x) => row >= x.first && row <= x.last && col >= x.left && col <= x.right);
  const found = treesIn(model, /!|LOOKUP\(|INDEX\(/iu, isNew).flatMap(({ cell, cells, root, t }): Read[] => {
    const here = at(cell.at.sheet, cell.at.row, cell.at.col);
    const own = here === undefined ? "" : headAt(here, cell.at.col);
    if (here === undefined || own === "") return [];
    const read = columnRead(root, t, cell.at, places);
    if (read === null) return [];
    const from = by.get(read.range.sheet)?.find((x) => x !== here && read.col >= x.left && read.col <= x.right && read.range.top <= x.last && read.range.bottom >= x.first);
    if (from === undefined) return [];
    const heads = Array.from({ length: from.right - from.left + 1 }, (_, k) => headAt(from, from.left + k).toLowerCase());
    const reads = headAt(from, read.col);
    const same = heads.flatMap((h, k) => (h === own.toLowerCase() ? [from.left + k] : []));
    return reads === "" || same.length !== 1 ? [] : [{ cell, cells, own, reads, here, from, col: read.col, right: same[0] ?? 0, plain: inner(root).kind !== "call" }];
  });
  const isCopy = (r: Read): boolean => found.some((x) => x.here === r.here && x.from === r.from && x.right === x.col);
  // "Trade price" is a price: which of the two is meant is the reader's to say.
  const isOneOf = (r: Read): boolean => r.reads.toLowerCase().endsWith(` ${r.own.toLowerCase()}`);
  const off = found.filter((r) => r.right !== r.col && !isOneOf(r) && (r.own.match(/\p{L}/gu) ?? []).length >= LETTERS && !ANY.test(r.own) && r.reads.split(" ").length <= SHORT && (!r.plain || isCopy(r)) && !isFilledFrom(r.from, r.right, r.here.sheet));
  return [...Map.groupBy(off, (r) => `${r.cell.at.sheet} ${r.cell.at.col} ${r.col}`).values()].flatMap((all): Finding[] => {
    const [first] = all;
    if (first === undefined) return [];
    const { cell, own, reads, from, col, right } = first;
    const cells = all.flatMap((r) => r.cells);
    const sheet = model.sheets.find((s) => s.key === cell.at.sheet)?.name ?? "";
    const one = formatA1({ top: cell.at.row, bottom: cell.at.row, left: cell.at.col, right: cell.at.col }, null);
    return [
      {
        ...{ key: `other column ${sheet} ${own} ${from.sheet.name} ${reads}`, at: cellsOn(sheet, cells.map((c) => c.at)), rank: 1 as const },
        seen: `under the heading "${cut(own, 40)}" ${cells.length === 1 ? "it reads" : "they read"} column ${columnLetters(col)} of "${from.sheet.name}", "${cut(reads, 40)}" (${one}: \`=${cell.formula?.stored ?? ""}\`), where column ${columnLetters(right)} is "${cut(own, 40)}"`,
        fix: `Read column ${columnLetters(right)}, or give the column the heading of what it reads`,
      },
    ];
  });
}
