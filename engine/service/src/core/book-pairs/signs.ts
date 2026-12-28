// What a cell holds, as a word to tell it by in another version of the workbook, whatever program wrote that one: a typed
// value to the 15 digits Excel keeps, a text whatever its line ends, a formula only that it is one, since what it reads
// moves with the rows.
import { MAX_ROWS } from "@agentic-office/types";
import { eachPart, FORMULA as FORMULA_KIND, HOLDS, HOLDS_BITS, isWith, once, type CellInput, type CellModel, type CellRows, type CellStore, type SheetModel } from "../sml/index.ts";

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

/** What of a sheet's lines holds something: its columns, and the last of its rows. */
interface Held {
  readonly cols: ReadonlySet<number>;
  readonly last: number;
}
const heldIn = (p: CellRows): Held =>
  once(p, "lines held", [], () => {
    const cols = new Set<number>();
    let last = 0;
    const put = (row: number, col: number): void => {
      last = row;
      cols.add(col);
    };
    const { columns: c, strings } = p;
    if (c === undefined || strings === undefined || p.isPlain !== true) {
      for (const n of p.rowNumbers()) for (const x of p.row(n)) if (n <= MAX_ROWS && signOf(x) !== "") put(n, x.at.col);
      return { cols, last };
    }
    for (let k = 0; k < c.rows.length && (c.rows[k] ?? 0) <= MAX_ROWS; k++)
      for (let n = c.first[k] ?? 0; n < (c.first[k + 1] ?? 0); n++) {
        if (!isWith(c, n, strings.unique)) continue;
        const [holds, v] = [(c.kinds[n] ?? 0) & HOLDS_BITS, c.values[n] ?? 0];
        const isBlank = ((c.kinds[n] ?? 0) & FORMULA_KIND) === 0 && ((holds === HOLDS.text && c.texts[v] === "") || (holds === HOLDS.shared && strings.text(v) === ""));
        if (!isBlank) put(c.rows[k] ?? 0, c.cols[n] ?? 0);
      }
    return { cols, last };
  });
export function heldLines(s: SheetModel): Held {
  const all = s.cells.parts.map(heldIn);
  return { cols: new Set(all.flatMap((h) => [...h.cols])), last: all.reduce((n, h) => Math.max(n, h.last), 0) };
}

/** The line of one row of a sheet; undefined for a blank one. */
export function lineAt(s: SheetModel, n: number): Line | undefined {
  const own = s.cells.row(n).flatMap((c) => { const sign = signOf(c); return sign === "" ? [] : [[c.at.col, sign] as const]; });
  return own.length === 0 ? undefined : { n, at: own.map(([at]) => at), signs: own.map(([, sign]) => sign) };
}
/** Whether two rows begin with one word: the sign of the first typed text of each. */
export function beginAlike(a: SheetModel, n: number, b: SheetModel, m: number): boolean {
  const word = (s: SheetModel, row: number): string | undefined => {
    const c = s.cells.row(row).find((x) => x.formula === null && x.input.kind === "text" && x.input.s !== "");
    return c === undefined ? undefined : signOf(c);
  };
  return word(a, n) === word(b, m);
}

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
