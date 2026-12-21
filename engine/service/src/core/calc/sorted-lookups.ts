// LOOKUP, VLOOKUP and HLOOKUP of the nearest match, and MATCH of type 1 or -1, over a sorted list as Excel searches
// it: past its empty cells and past cells of another kind than the value it looks for. IronCalc 0.9.1 reads an empty
// cell as 0, so over A2:A50 with four rows filled it ends on an empty row, and it puts a text after every number. So
// the engine is handed the search run by run: the filled cells of one kind that stand together, the last run first,
// as the last run that has a match holds the nearest one of a sorted list. A list of nothing has no match, #N/A.
// XLOOKUP and XMATCH of the nearest match are handed their list down to its last filled cell.
import {
  columnLetters,
  MAX_COLS,
  MAX_ROWS,
  quoteSheet,
  type CellAt,
  type RangeAt,
  type SheetKey,
} from "@agentic-office/types";
import { soleToken } from "../formula/calls.ts";
import {
  callsOf,
  functionName,
  readFormula,
  readTokens,
  tokenizeFormula,
  type Call,
  type FormulaRef,
  type SheetNames,
  type Tokens,
} from "../formula/index.ts";
import type { CellModel, WorkbookModel } from "../sml/index.ts";
import { sheetNamesOf, tableCells } from "./affected.ts";
import { allCells } from "./cells.ts";
import { nameOf } from "./named.ts";

/** What a list's positions run along: down its rows, or across its columns. */
type Axis = "down" | "across";
/** The kind of a filled cell's value as the file stores it; null for a formula with no value yet. */
type Kind = "number" | "text" | "bool" | "error" | null;
interface Filled {
  readonly at: number;
  readonly kind: Kind;
}
/** Filled cells of one kind that stand together, as positions of the list from 0. */
interface Run {
  readonly from: number;
  readonly to: number;
  readonly kind: Kind;
}

/** More runs than this, and the list is no table of steps: the formula stays as it is. */
const RUNS = 40;

const ASCENDING: ReadonlySet<string> = new Set(["1", "TRUE", "TRUE()"]);
/** What a list with no match gives. */
const NONE = "NA()";
const NEAREST: ReadonlySet<string> = new Set(["1", "-1"]);

const area = (r: RangeAt, sheet: string): string =>
  `${quoteSheet(sheet)}!$${columnLetters(r.left)}$${r.top}:$${columnLetters(r.right)}$${r.bottom}`;

const lengthOf = (r: RangeAt, axis: Axis): number =>
  axis === "down" ? r.bottom - r.top + 1 : r.right - r.left + 1;

/** What a list of one row or one column runs along; null for a table. */
const axisOf = (r: RangeAt): Axis | null =>
  r.left === r.right ? "down" : r.top === r.bottom ? "across" : null;
const longer = (r: RangeAt): Axis =>
  lengthOf(r, "down") >= lengthOf(r, "across") ? "down" : "across";
/** The table's first or last line along the axis. */
const firstOf = (r: RangeAt, axis: Axis): RangeAt =>
  axis === "down" ? { ...r, right: r.left } : { ...r, bottom: r.top };
const lastOf = (r: RangeAt, axis: Axis): RangeAt =>
  axis === "down" ? { ...r, left: r.right } : { ...r, top: r.bottom };

const kindOf = (c: CellModel): Kind => c.cached?.kind ?? null;
const holds = (c: CellModel): boolean => c.formula !== null || c.cached !== null;

/** A lookup's list to search, and the call as the engine is handed it over a run of that list. */
interface Search {
  readonly list: RangeAt;
  readonly axis: Axis;
  /** The call over the run, an error #N/A where the run holds no match. */
  readonly test: (r: Run) => string;
  readonly result: (r: Run) => string;
}

/** A call's name and arguments: each as text, worked over already, and the range it names, where it names one. */
interface Lookup {
  readonly name: string;
  readonly args: readonly string[];
  readonly ranges: readonly (RangeAt | null)[];
  /** The first argument, the value to look for, is a reference to more than one cell. */
  readonly many: boolean;
}

export class SortedLookups {
  readonly #model: WorkbookModel;
  readonly #names: SheetNames;
  readonly #runs = new Map<string, readonly Run[]>();
  #lines: ReadonlyMap<string, readonly Filled[]> | null = null;

  constructor(model: WorkbookModel) {
    this.#model = model;
    this.#names = sheetNamesOf(model);
  }

  /** The formula the engine computes for this one, which stands at `at`. */
  engineLookups(stored: string, at: CellAt): string {
    if (!/LOOKUP|MATCH/iu.test(stored)) return stored;
    const tokenized = tokenizeFormula(stored);
    if (!tokenized.ok) return stored;
    const t = tokenized.tokens;
    const calls = callsOf(t.list)
      .filter((c) => /LOOKUP$|MATCH$/u.test(this.#fn(t, c)))
      .sort((a, b) => a.func - b.func);
    let out = "";
    let done = 0;
    for (const c of calls) {
      const [first, last] = [t.list[c.func], t.list[c.close]];
      if (first === undefined || last === undefined || first.start < done) continue;
      out += stored.slice(done, first.start) + this.#call(t, c, at);
      done = last.end;
    }
    return out + stored.slice(done);
  }

  #fn(t: Tokens, c: Call): string {
    const tok = t.list[c.func];
    return tok?.kind === "func" ? functionName(tok.name) : "";
  }

  #call(t: Tokens, c: Call, at: CellAt): string {
    const refs = readTokens(t, this.#names).refs;
    const texts = c.args.map(([from, to]) =>
      t.text.slice(t.list[from]?.start ?? 0, from === to ? (t.list[from]?.start ?? 0) : t.list[to - 1]?.end),
    );
    const ranges = c.args.map((arg) => {
      const start = t.list[soleToken(t.list, arg) ?? -1]?.start;
      const ref = refs.find((r) => r.span[0] === start);
      return ref === undefined ? null : this.#range(ref, at);
    });
    const [value] = ranges;
    const x: Lookup = {
      name: t.text.slice(t.list[c.func]?.start, t.list[c.func]?.end),
      args: texts.map((text) => this.engineLookups(text, at)),
      ranges,
      many: value != null && (value.top !== value.bottom || value.left !== value.right),
    };
    const fn = this.#fn(t, c);
    return this.#nearest(fn, x) ?? this.#next(fn, x) ?? `${x.name}(${x.args.join(",")})`;
  }

  /** The search handed run by run, or null where it is no nearest match over a list of cells. */
  #nearest(fn: string, x: Lookup): string | null {
    const s = this.#search(fn, x);
    if (s === null || x.args[0]?.trim() === "") return null;
    const runs = this.#runsOf(s.list, s.axis);
    if (runs.length > RUNS) return null;
    return runs.reduce((before, r) => {
      const [test, result, text] = [s.test(r), s.result(r), this.#textAmongNumbers(s, x, r)];
      if (before === NONE) return text === null ? result : `IF(${text},${NONE},${result})`;
      const none = text === null ? `ISNA(${test})` : `IF(${text},TRUE,ISNA(${test}))`;
      return `IF(${none},${before},${result})`;
    }, NONE);
  }

  /** Whether a text is looked for in a run of numbers: Excel finds no match, where IronCalc finds the last of them. */
  #textAmongNumbers(s: Search, x: Lookup, r: Run): string | null {
    if (x.many || r.kind === "text") return null;
    const first = this.#part(s.list, s.axis, { from: r.from, to: r.from });
    return `AND(ISTEXT(${x.args[0] ?? ""}),ISNUMBER(${first}))`;
  }

  #search(fn: string, x: Lookup): Search | null {
    if (fn === "MATCH") return this.#match(x);
    if (fn === "VLOOKUP") return this.#table(fn, "down", x);
    if (fn === "HLOOKUP") return this.#table(fn, "across", x);
    return fn === "LOOKUP" ? this.#lookup(x) : null;
  }

  #match(x: Lookup): Search | null {
    const [value = "", , given = ""] = x.args;
    const type = x.args.length === 2 ? "1" : given.trim().toUpperCase();
    const list = x.ranges[1] ?? null;
    if (list === null || !(ASCENDING.has(type) || type === "-1")) return null;
    const axis = axisOf(list);
    if (axis === null) return null;
    const test = (r: Run): string => `MATCH(${value},${this.#part(list, axis, r)},${type})`;
    const result = (r: Run): string => (r.from === 0 ? test(r) : `(${r.from}+${test(r)})`);
    return { list, axis, test, result };
  }

  #table(fn: string, axis: Axis, x: Lookup): Search | null {
    const [value = "", , line = "", nearest = "TRUE"] = x.args;
    const table = x.ranges[1] ?? null;
    if (table === null || x.args.length < 3 || !ASCENDING.has(nearest.trim().toUpperCase())) return null;
    const list = firstOf(table, axis);
    const over = (of: RangeAt, n: string) => (r: Run) =>
      `${fn}(${value},${this.#part(of, axis, r)},${n},TRUE)`;
    return { list, axis, test: over(list, "1"), result: over(table, line) };
  }

  /** LOOKUP(x, list, given), and LOOKUP(x, table): the longer side of the table is searched, its other end given. */
  #lookup(x: Lookup): Search | null {
    const [value = ""] = x.args;
    const [, table = null, vector = null] = x.ranges;
    if (table === null || x.args.length !== (vector === null ? 2 : 3)) return null;
    const axis = vector !== null ? axisOf(table) : longer(table);
    const along = vector !== null ? axisOf(vector) : axis;
    if (axis === null || along === null) return null;
    const list = firstOf(table, axis);
    const given = vector ?? lastOf(table, axis);
    return {
      list,
      axis,
      test: (r) => `LOOKUP(${value},${this.#part(list, axis, r)})`,
      result: (r) => `LOOKUP(${value},${this.#part(list, axis, r)},${this.#part(given, along, r)})`,
    };
  }

  /** XLOOKUP and XMATCH of the nearest match, their list and what it gives cut after its last filled cell. */
  #next(fn: string, x: Lookup): string | null {
    if (fn !== "XMATCH" && fn !== "XLOOKUP") return null;
    const [, list = null, given = null] = x.ranges;
    if (list === null || !NEAREST.has(x.args[fn === "XMATCH" ? 2 : 4]?.trim() ?? "")) return null;
    const axis = axisOf(list);
    const last = axis === null ? undefined : this.#runsOf(list, axis).at(-1)?.to;
    if (axis === null || last === undefined) return null;
    if (fn === "XLOOKUP" && (given === null || lengthOf(given, axis) !== lengthOf(list, axis))) return null;
    const cut = new Map([[1, list], ...(fn === "XLOOKUP" && given !== null ? [[2, given] as const] : [])]);
    const args = x.args.map((a, i) => {
      const r = cut.get(i);
      return r === undefined ? a : this.#part(r, axis, { from: 0, to: last });
    });
    return `${x.name}(${args.join(",")})`;
  }

  /** The range's positions `from` to `to` along the axis, as the engine reads it. */
  #part(r: RangeAt, axis: Axis, { from, to }: Pick<Run, "from" | "to">): string {
    const p =
      axis === "down"
        ? { ...r, top: r.top + from, bottom: r.top + to }
        : { ...r, left: r.left + from, right: r.left + to };
    return area(p, this.#model.sheets.find((s) => s.key === r.sheet)?.name ?? "");
  }

  /** The one range a reference names; null for a reference to several, to another workbook, or a name of anything else. */
  #range(ref: FormulaRef, at: CellAt): RangeAt | null {
    switch (ref.kind) {
      case "cell":
      case "range":
        return { ...ref.range, sheet: ref.sheet ?? at.sheet };
      case "whole_cols":
        return { sheet: ref.sheet ?? at.sheet, top: 1, bottom: MAX_ROWS, left: ref.first, right: ref.last };
      case "whole_rows":
        return { sheet: ref.sheet ?? at.sheet, top: ref.first, bottom: ref.last, left: 1, right: MAX_COLS };
      case "structured":
        return tableCells(this.#model, ref, at)?.[0] ?? null;
      case "name": {
        const n = nameOf(this.#model, ref.name, ref.sheet ?? at.sheet);
        const [only, ...more] = n === undefined ? [] : readFormula(n.formula, this.#names).refs;
        const whole = only !== undefined && only.span[0] === 0 && only.span[1] === n?.formula.length;
        if (!whole || more.length > 0 || only.kind === "name") return null;
        return this.#range(only, { ...at, sheet: n?.scope ?? at.sheet });
      }
      case "three_d":
      case "external":
        return null;
    }
  }

  /** The list's runs of filled cells, in order. */
  #runsOf(list: RangeAt, axis: Axis): readonly Run[] {
    const [line, first, last] =
      axis === "down" ? [list.left, list.top, list.bottom] : [list.top, list.left, list.right];
    const key = `${lineKey(list.sheet, axis, line)} ${first} ${last}`;
    const known = this.#runs.get(key);
    if (known !== undefined) return known;
    this.#lines ??= linesOf(this.#model);
    const runs: Run[] = [];
    for (const c of this.#lines.get(lineKey(list.sheet, axis, line)) ?? []) {
      if (c.at < first || c.at > last) continue;
      const at = c.at - first;
      const run = runs.at(-1);
      if (run?.to === at - 1 && (run.kind === null || c.kind === null || run.kind === c.kind))
        runs[runs.length - 1] = { ...run, to: at, kind: run.kind ?? c.kind };
      else runs.push({ from: at, to: at, kind: c.kind });
    }
    this.#runs.set(key, runs);
    return runs;
  }
}

const lineKey = (sheet: SheetKey, axis: Axis, line: number): string =>
  `${String(sheet)} ${axis} ${line}`;

/** The filled cells of each column and each row of the workbook, in order. */
function linesOf(model: WorkbookModel): ReadonlyMap<string, readonly Filled[]> {
  const out = new Map<string, Filled[]>();
  const put = (key: string, f: Filled): void => {
    const line = out.get(key);
    if (line === undefined) out.set(key, [f]);
    else line.push(f);
  };
  for (const c of allCells(model)) {
    if (!holds(c)) continue;
    const kind = kindOf(c);
    put(lineKey(c.at.sheet, "down", c.at.col), { at: c.at.row, kind });
    put(lineKey(c.at.sheet, "across", c.at.row), { at: c.at.col, kind });
  }
  return out;
}
