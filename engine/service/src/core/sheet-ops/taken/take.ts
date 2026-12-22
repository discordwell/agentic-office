// The number format a new formula takes from the cells it reads, as Excel gives one a person types into a cell of
// General: £21.50 for the sum of £12.50 and £9.00. Excel looks at the first cell alone; here every number the formula
// reads must be of one form, and a ratio, a count or a difference of dates stays the plain number it is.
import type { CellAt, RangeAt } from "@agentic-office/types";
import { sheetNamesOf } from "../../calc/affected.ts";
import { keyOf } from "../../calc/cells.ts";
import { valueOf } from "../../regions/grid.ts";
import type { CellModel, WorkbookModel } from "../../sml/index.ts";
import { sheetOf } from "../context.ts";
import { finer, formOf, sameFamily, type Form } from "./form.ts";
import { resultShape, type Book } from "./reads.ts";
import { CUT, either, MIXED, NONE, PLAIN, shapeOf, type Shape } from "./shape.ts";

export interface Taken {
  readonly at: CellAt;
  readonly code: string;
}

/** Cells of one range looked at, and the numbers among them that settle what the rest are. */
const LOOKED = 20_000;
const SETTLED = 1_000;
/** New formulas read through one another, as a running total's are, before the last of them is read on its own. */
const DEEP = 200;
class TooDeep extends Error {
  readonly at: CellAt;
  constructor(at: CellAt) {
    super("a long chain of formulas");
    this.at = at;
  }
}

const cellAt = (model: WorkbookModel, at: CellAt): CellModel | undefined =>
  sheetOf(model, at.sheet)?.cells.get(at.row, at.col);
const codeOf = (model: WorkbookModel, c: CellModel): string => model.styles.xf(c.xf)?.code ?? "General";

/** The form holds the whole value: 21.5 in 0.0, not in 0. */
function holds(form: Form, n: number): boolean {
  const scale = 10 ** form.decimals;
  return Math.abs(Math.round(n * scale) / scale - n) <= 1e-9 * Math.max(1, Math.abs(n));
}

class Shapes {
  readonly #book: Book;
  readonly #fresh: ReadonlySet<string>;
  readonly #cells = new Map<string, Shape>();
  readonly #ranges = new Map<string, Shape>();
  /** The new formulas being read, each through the one before it. */
  #open: string[] = [];

  constructor(model: WorkbookModel, fresh: ReadonlySet<string>) {
    this.#fresh = fresh;
    this.#book = { model, sheets: sheetNamesOf(model), inRange: (r) => this.#range(r) };
  }

  /** What the numbers of a new formula are, the far end of a long chain read first. */
  of(at: CellAt): Shape {
    const chain = [at];
    for (;;) {
      const next = chain.at(-1) ?? at;
      try {
        const s = this.#formula(next);
        chain.pop();
        if (chain.length === 0) return s;
      } catch (error) {
        if (!(error instanceof TooDeep)) throw error;
        for (const key of this.#open) this.#cells.delete(key);
        this.#open = [];
        // The chain comes round to itself, as in a workbook that iterates.
        if (chain.some((c) => keyOf(c) === keyOf(error.at))) this.#cells.set(keyOf(error.at), MIXED);
        else chain.push(error.at);
      }
    }
  }

  #formula(at: CellAt): Shape {
    const key = keyOf(at);
    const had = this.#cells.get(key);
    if (had !== undefined) return had;
    const c = cellAt(this.#book.model, at);
    if (c?.formula == null) return NONE;
    if (this.#open.length === DEEP) throw new TooDeep(at);
    this.#cells.set(key, MIXED);
    this.#open.push(key);
    const s = resultShape(this.#book, at, c.formula);
    this.#open.pop();
    const v = valueOf(c);
    const lost = s.is === "form" && s.exact && v?.kind === "number" && !holds(s.form, v.n);
    const shape = lost ? CUT : s;
    this.#cells.set(key, shape);
    return shape;
  }

  #cell(c: CellModel): Shape {
    if (valueOf(c)?.kind !== "number") return NONE;
    const code = codeOf(this.#book.model, c);
    const form = formOf(code);
    if (form !== null) return shapeOf(form);
    if (code !== "General") return MIXED;
    return this.#fresh.has(keyOf(c.at)) ? this.#formula(c.at) : PLAIN;
  }

  #range(r: RangeAt): Shape {
    const key = `${String(r.sheet)}!${r.top},${r.left},${r.bottom},${r.right}`;
    let s = this.#ranges.get(key);
    if (s === undefined) {
      s = this.#read(r);
      this.#ranges.set(key, s);
    }
    return s;
  }

  /** The numbers of a range; of a range still empty, the forms its cells wait for them in. */
  #read(r: RangeAt): Shape {
    const { model } = this.#book;
    const cells = sheetOf(model, r.sheet)?.cells;
    const last = Math.min(r.bottom, cells?.rowNumbers().at(-1) ?? 0);
    let [numbers, waiting, looked, settled]: [Shape, Shape, number, number] = [NONE, NONE, 0, 0];
    for (let row = r.top; row <= last; row++)
      for (const c of cells?.row(row) ?? []) {
        if (c.at.col < r.left || c.at.col > r.right) continue;
        const s = this.#cell(c);
        numbers = either(numbers, s);
        if (numbers.is === "mixed" || ++looked === LOOKED) return numbers;
        if (s.is !== "none" && ++settled === SETTLED) return numbers;
        const form = valueOf(c) === null ? formOf(codeOf(model, c)) : null;
        if (form !== null) waiting = either(waiting, shapeOf(form));
      }
    return numbers.is === "none" ? waiting : numbers;
  }
}

const BESIDE = [
  [-1, 0],
  [1, 0],
  [0, -1],
  [0, 1],
] as const;

/** An older cell beside this one holds the same formula and shows it plain: its column or row is a plain one. */
function besidePlain(model: WorkbookModel, at: CellAt, fresh: ReadonlySet<string>): boolean {
  const own = cellAt(model, at)?.formula?.relative;
  return BESIDE.some(([down, right]) => {
    const beside = { sheet: at.sheet, row: at.row + down, col: at.col + right };
    const c = cellAt(model, beside);
    return (
      c?.formula != null &&
      c.formula.relative === own &&
      !fresh.has(keyOf(beside)) &&
      codeOf(model, c) === "General"
    );
  });
}

/** A date or a length of time below nothing shows as ####. */
function negativeTime(model: WorkbookModel, at: CellAt, form: Form): boolean {
  const c = cellAt(model, at);
  const v = c === undefined ? null : valueOf(c);
  return (form.kind === "date" || form.kind === "time") && v?.kind === "number" && v.n < 0;
}

/**
 * The formats one formula takes in the cells it was written to, alike in all whose numbers are of one form: £45.00
 * above £12.50, the row still empty too. Where one of them would lose decimals, none of its kind takes any.
 */
function ofGroup(model: WorkbookModel, group: readonly CellAt[], shapes: Shapes): Taken[] {
  const forms: { at: CellAt; form: Form }[] = [];
  const blank: CellAt[] = [];
  let lost = false;
  for (const at of group) {
    const s = shapes.of(at);
    if (s.is === "form") forms.push({ at, form: s.form });
    else if (s.is === "none") blank.push(at);
    else if (s.is === "plain" && s.cut === true) lost = true;
  }
  const kept = lost ? forms.filter((f) => f.form.kind !== "number") : forms;
  const families: Form[] = [];
  for (const { form } of kept) {
    const k = families.findIndex((f) => sameFamily(f, form));
    const held = families[k];
    if (held === undefined) families.push(form);
    else families[k] = finer(held, form);
  }
  const [only, ...others] = families;
  // A cell with nothing to read yet follows its own column: beside a total of amounts may stand one of counts.
  const cols = new Set(kept.map((f) => f.at.col));
  const waiting =
    only === undefined || others.length > 0
      ? []
      : blank.flatMap((at) => (cols.has(at.col) ? [{ at, form: only }] : []));
  return [...kept, ...waiting].flatMap(({ at, form }) => {
    const f = families.find((x) => sameFamily(x, form)) ?? form;
    return negativeTime(model, at, f) ? [] : [{ at, code: f.code }];
  });
}

/** The formats the new formulas at `fresh` take; none where a formula takes none. Each is in a cell of General. */
export function takenFormats(model: WorkbookModel, fresh: readonly CellAt[]): Taken[] {
  const keys = new Set(fresh.map(keyOf));
  const shapes = new Shapes(model, keys);
  const groups = new Map<string, CellAt[]>();
  for (const at of fresh) {
    const key = `${String(at.sheet)}|${cellAt(model, at)?.formula?.relative ?? ""}`;
    const had = groups.get(key);
    if (had === undefined) groups.set(key, [at]);
    else had.push(at);
  }
  return [...groups.values()].flatMap((g) =>
    g.some((at) => besidePlain(model, at, keys)) ? [] : ofGroup(model, g, shapes),
  );
}

/** The formula at `at` gives a number of no form, as a count, a ratio or the days between two dates. */
export function givesPlain(model: WorkbookModel, at: CellAt): boolean {
  return new Shapes(model, new Set([keyOf(at)])).of(at).is === "plain";
}
