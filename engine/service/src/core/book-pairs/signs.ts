// What a cell holds, as a word to tell it by in another version of the workbook, whatever program wrote that one: a typed
// value to the 15 digits Excel keeps, a text whatever its line ends, a formula only that it is one, since what it reads
// moves with the rows.
import { MAX_ROWS } from "@agentic-office/types";
import { eachPart, type CellInput, type CellModel, type CellRows, type CellStore, type SheetModel } from "../sml/index.ts";

/** A formula's sign, which tells no row from another. */
export const FORMULA = "=";

const LINE_END = /_x000D_|\r\n?/gu;
export const textSign = (s: string): string => (s.includes("\r") || s.includes("_x000D_") ? s.replace(LINE_END, (m, at: number) => (m === "_x000D_" && s[at + 7] === "\n" ? "" : "\n")) : s);
export const numberSign = (n: number): string => String(Number.isInteger(n) ? n : Number(n.toPrecision(15)));

export function inputSign(i: CellInput): string {
  switch (i.kind) {
    case "empty":
      return "";
    case "formula":
      return FORMULA;
    case "number":
      return `n${numberSign(i.n)}`;
    case "text":
      return i.s === "" ? "" : `t${textSign(i.s)}`;
    case "bool":
      return i.b ? "bTRUE" : "bFALSE";
    case "error":
      return `e${i.e}`;
  }
}

/** A value some programs store as a formula: =TRUE(), =#N/A. */
const AS_FORMULA = /^(?:(TRUE|FALSE)(?:\(\))?|(#[A-Z/0!?]+))$/iu;
function formulaSign(stored: string): string {
  const m = stored.length > 13 ? null : AS_FORMULA.exec(stored);
  return m === null ? FORMULA : m[1] === undefined ? `e${stored.toUpperCase()}` : `b${m[1].toUpperCase()}`;
}

/** "" for a cell that holds nothing of its own: an empty one, or one that another's array or a pivot fills. */
export const signOf = (c: CellModel): string => (c.role === "pivot_cell" ? "" : c.formula !== null ? formulaSign(c.formula.stored) : inputSign(c.input));

/** One line of a sheet, a row or a column, by the signs of its cells along it. */
export interface Line {
  readonly n: number;
  /** Ascending. */
  readonly at: readonly number[];
  readonly signs: readonly string[];
}

/** The line of a row, by what stands for it: the same object for a row that is the same in two versions; null for a blank one. */
const LINES = new WeakMap<object, Line | null>();
const SHEETS = new WeakMap<object, readonly Line[]>();

/** The rows of a sheet that hold something, in their order. */
export function rowLines(s: SheetModel): readonly Line[] {
  const known = SHEETS.get(s.cells);
  if (known !== undefined) return known;
  const out = eachPart(s.cells, "lines", [], (p) => linesIn(p, s.cells)).flat();
  SHEETS.set(s.cells, out);
  return out;
}

/** The lines of a piece of the cells. */
function linesIn(piece: CellRows, cells: CellStore): readonly Line[] {
  const out: Line[] = [];
  for (const n of piece.rowNumbers()) {
    // A row past a sheet's last one, which some files name, is none that Excel shows.
    if (n > MAX_ROWS) break;
    const own = cells.same(n);
    const had = own === undefined ? undefined : LINES.get(own);
    if (had !== undefined) {
      if (had !== null) out.push(had);
      continue;
    }
    const at: number[] = [];
    const signs: string[] = [];
    for (const c of piece.row(n)) {
      const sign = signOf(c);
      if (sign === "") continue;
      at.push(c.at.col);
      signs.push(sign);
    }
    const line = at.length > 0 ? { n, at, signs } : null;
    if (own !== undefined) LINES.set(own, line);
    if (line !== null) out.push(line);
  }
  return out;
}

const WORDS = /[\p{L}\p{N}]+/gu;
/** Whether one of two texts has every word of the other, and more: "Tar" and "Tar, black". */
export function isReworded(a: string, b: string): boolean {
  const [x, y] = [a, b].map((t) => new Set(t.slice(1).toLowerCase().match(WORDS))) as [Set<string>, Set<string>];
  const [few, many] = x.size <= y.size ? [x, y] : [y, x];
  return few.size > 0 && [...few].every((w) => many.has(w));
}
