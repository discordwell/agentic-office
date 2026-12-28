// A formula by its form: every cell of a list may hold a text of its own and all of them read alike, each from its own
// place. What a form reads, calls and is relative to its cell is worked out once, for the first cell that has it.
import { MAX_COLS, MAX_ROWS } from "@agentic-office/types";
import { readTokens, UNPARSED } from "./read.ts";
import { scanStructured } from "./lex.ts";
import { relativeTokens } from "./relative.ts";
import { isWrittenIn, rowPattern, type RowPattern } from "./rows-named.ts";
import type { Corner, Tokens } from "./syntax.ts";
import { tokenizeFormula } from "./tokens.ts";
import type { CellPos } from "./translate.ts";
import type { FormulaReading, SheetNames } from "./types.ts";

export interface FormulaForm extends Pick<FormulaReading, "parsed" | "functions" | "volatile"> {
  readonly relative: string;
  /** The formula of the first cell that has it, and that cell. */
  readonly stored: string;
  readonly at: CellPos;
  /**
   * The last row it names with a $, and how far under its own cell the last that moves with it is; null for a reference
   * over several sheets, which a change of any of them concerns.
   */
  readonly rows: { readonly fixed: number; readonly down: number } | null;
  /** It names cells or whole columns by their letters, which a change of columns may move. */
  readonly isByColumn: boolean;
  /** How far the references that move with the cell reach from it; null where a move may turn one's corners round. */
  readonly reach: { readonly up: number; readonly down: number; readonly left: number; readonly right: number } | null;
}

const isWord = (c: number): boolean =>
  (c >= 0x61 && c <= 0x7a) || (c >= 0x41 && c <= 0x5a) || (c >= 0x30 && c <= 0x39) || c === 0x24 || c === 0x5f || c === 0x2e || c === 0x5c || c === 0x3f || c > 0x7f;
const isDigit = (c: number): boolean => c >= 0x30 && c <= 0x39;
const CELL = /^(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d{0,6})$/u;
const COLUMN = /^(\$?)([A-Za-z]{1,3})$/u;
const ROW = /^[1-9]\d{0,6}$/u;
const columnOf = (letters: string): number => [...letters.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);

/**
 * A text two formulas share only where they have the same form: the formula with each cell it names, and each whole row or
 * column, as far from its own cell as it stands. Some formulas of one form have texts apart; they are read twice.
 */
export function formKey(stored: string, { row, col }: CellPos): string {
  let out = "";
  let from = 0;
  for (let i = 0; i < stored.length; ) {
    const c = stored.charCodeAt(i);
    if (c === 0x22 || c === 0x27) {
      const end = stored.indexOf(stored.charAt(i), i + 1);
      i = end < 0 ? stored.length : end + 1;
      continue;
    }
    // Names of columns and books, which may look like cells. Where their end is not plain, the formula has a form of its own.
    if (c === 0x5b) {
      const end = scanStructured(stored, i);
      if (end === null || stored.slice(i, end).includes("'")) return `${stored}\u0001${row},${col}`;
      i = end;
      continue;
    }
    if (!isWord(c)) {
      i++;
      continue;
    }
    let end = i + 1;
    while (end < stored.length && isWord(stored.charCodeAt(end))) end++;
    const next = stored.charCodeAt(end);
    // A function's name, a sheet's or a table's.
    if (next === 0x28 || next === 0x21 || next === 0x5b) {
      i = end;
      continue;
    }
    // Sheets from one to another, Q1:Q4!B2, are names too, though they look like cells.
    if (next === 0x3a) {
      let last = end + 1;
      while (isWord(stored.charCodeAt(last))) last++;
      if (last > end + 1 && stored.charCodeAt(last) === 0x21) {
        i = last;
        continue;
      }
    }
    const word = stored.slice(i, end);
    const beside = next === 0x3a || stored.charCodeAt(i - 1) === 0x3a;
    const cell = CELL.exec(word);
    const column = beside ? COLUMN.exec(word) : null;
    let named: string | null = null;
    if (cell !== null) {
      const [x, y] = [columnOf(cell[2] ?? ""), Number(cell[4])];
      if (x <= MAX_COLS && y <= MAX_ROWS) named = `\u0002${cell[1] === "$" ? x : `c${x - col}`}${cell[3] === "$" ? "$" : "r"}${cell[3] === "$" ? y : y - row}`;
    } else if (column !== null) named = `\u0003${column[1] === "$" ? word : `c${columnOf(column[2] ?? "") - col}`}`;
    else if (beside && isDigit(c) && ROW.test(word)) named = `\u0004${Number(word) - row}`;
    if (named !== null) {
      out += stored.slice(from, i) + named;
      from = end;
    }
    i = end;
  }
  return out + stored.slice(from);
}

function reachOf({ list }: Tokens, at: CellPos): FormulaForm["reach"] {
  const reach = { up: 0, down: 0, left: 0, right: 0 };
  let turns = false;
  const across = (a: Corner, b: Corner, own: number, back: "up" | "left", on: "down" | "right"): void => {
    if (a.abs !== b.abs || a.n > b.n) turns = true;
    for (const x of [a, b]) {
      if (x.abs) continue;
      reach[back] = Math.max(reach[back], own - x.n);
      reach[on] = Math.max(reach[on], x.n - own);
    }
  };
  for (const t of list) {
    if (t.kind !== "ref") continue;
    const g = t.target;
    if (g.kind === "cell" || g.kind === "area") {
      const b = g.kind === "cell" ? g.a : g.b;
      across(g.a.row, b.row, at.row, "up", "down");
      across(g.a.col, b.col, at.col, "left", "right");
    } else if (g.kind === "rows") across(g.a, g.b, at.row, "up", "down");
    else if (g.kind === "cols") across(g.a, g.b, at.col, "left", "right");
  }
  return turns ? null : reach;
}

function rowsNamed({ list }: Tokens, at: CellPos): FormulaForm["rows"] {
  let [fixed, down] = [0, -Infinity];
  for (const t of list) {
    if (t.kind !== "ref") continue;
    if (t.prefix?.last != null) return null;
    const g = t.target;
    const corners = g.kind === "cell" ? [g.a.row] : g.kind === "area" ? [g.a.row, g.b.row] : g.kind === "rows" ? [g.a, g.b] : [];
    for (const { n, abs } of corners) [fixed, down] = abs ? [Math.max(fixed, n), down] : [fixed, Math.max(down, n - at.row)];
  }
  return { fixed, down };
}

/** Whether the formula moved from the form's first cell to this one names cells of the sheet throughout, in the same order. */
export const movesTo = ({ reach }: FormulaForm, { row, col }: CellPos): boolean =>
  reach !== null && row - reach.up >= 1 && row + reach.down <= MAX_ROWS && col - reach.left >= 1 && col + reach.right <= MAX_COLS;

/** So many formulas of one form in a row, after which a column's next is held against them. */
const ENOUGH = 2;

/** Forms down one column: a formula that is the one above with its own rows in it is of its form, and is not gone through. */
export class FormAbove {
  readonly #forms: Forms;
  #last: FormulaForm | null = null;
  #times = 0;
  #pattern: RowPattern | null = null;

  constructor(forms: Forms) {
    this.#forms = forms;
  }

  of(stored: string, at: CellPos): FormulaForm {
    if (this.#last !== null && this.#pattern !== null && isWrittenIn(this.#pattern, at.row, stored)) return this.#last;
    const form = this.#forms.of(stored, at);
    if (form !== this.#last) [this.#last, this.#times, this.#pattern] = [form, 0, null];
    if (++this.#times === ENOUGH && form.parsed) {
      const t = tokenizeFormula(stored);
      this.#pattern = t.ok ? rowPattern(t.tokens, at.row) : null;
    }
    return form;
  }
}

/** The forms met in one workbook. */
export class Forms {
  readonly #names: SheetNames;
  readonly #known = new Map<string, FormulaForm>();
  /** Those of the formulas that do not read, each a form of its own, by their texts. */
  readonly #unread = new Map<string, FormulaForm>();

  constructor(names: SheetNames) {
    this.#names = names;
  }

  /** The form of the formula right above, or above some others, in a column: most often that of the next one too. */
  above(): FormAbove {
    return new FormAbove(this);
  }

  of(stored: string, at: CellPos): FormulaForm {
    const key = formKey(stored, at);
    const known = this.#known.get(key) ?? this.#unread.get(stored);
    if (known !== undefined) return known;
    const t = tokenizeFormula(stored);
    const { parsed, functions, volatile } = t.ok ? readTokens(t.tokens, this.#names) : UNPARSED;
    const form: FormulaForm = {
      parsed: parsed && stored !== "",
      functions,
      volatile,
      relative: t.ok ? relativeTokens(t.tokens, at) : `=${stored}`,
      stored,
      at: { row: at.row, col: at.col },
      rows: t.ok ? rowsNamed(t.tokens, at) : null,
      isByColumn: !t.ok || t.tokens.list.some((x) => x.kind === "ref" && (x.target.kind === "cell" || x.target.kind === "area" || x.target.kind === "cols")),
      reach: t.ok ? reachOf(t.tokens, at) : null,
    };
    if (t.ok) this.#known.set(key, form);
    else this.#unread.set(stored, form);
    return form;
  }
}
