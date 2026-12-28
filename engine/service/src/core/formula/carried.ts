// The formulas down a list through a change of rows: one text with other row numbers in it, moved for each by the numbers
// alone. The tokens of the first are cut at the rows they name; another formula is taken for one of them where its text is
// that one's with its own rows, and what a number does not decide goes the long way (shift.ts).
import { MAX_ROWS } from "@agentic-office/types";
import type { FormulaForm } from "./forms.ts";
import { refText } from "./print.ts";
import { placement, type FormulaSite, type LineChange } from "./shift.ts";
import type { Tokens } from "./syntax.ts";
import { tokenizeFormula } from "./tokens.ts";

/** A row that a formula names: with a $ the row itself, else so many from the formula's own. */
interface Slot {
  readonly abs: boolean;
  readonly n: number;
  /** It is one of the sheet that changes. */
  readonly isHere: boolean;
  /** The second row of a range, whose first is the slot before it. */
  readonly isEnd: boolean;
}
interface Pattern {
  /** The text before each slot, and behind the last. */
  readonly between: readonly string[];
  readonly slots: readonly Slot[];
}

const CELL = /^(.*[^\d])(\d+)$/su;
const AREA = /^(.*?[^\d])(\d+)(:\$?[A-Za-z]{1,3}\$?)(\d+)$/su;

function patternOf({ list, text }: Tokens, row: number, site: FormulaSite, change: LineChange): Pattern | null {
  const between = [""];
  const slots: Slot[] = [];
  const say = (s: string): void => void (between[between.length - 1] += s);
  const name = (r: { readonly n: number; readonly abs: boolean }, isHere: boolean, isEnd: boolean): void => {
    slots.push({ abs: r.abs, n: r.abs ? r.n : r.n - row, isHere, isEnd });
    between.push("");
  };
  for (const t of list) {
    const own = text.slice(t.start, t.end);
    if (t.kind !== "ref") {
      say(own);
      continue;
    }
    const where = placement(t, site, change);
    if (typeof where !== "string" || t.target.kind === "rows") return null;
    if (t.target.kind !== "cell" && t.target.kind !== "area") {
      say(own);
      continue;
    }
    // One that moves is printed anew: written otherwise, as "a1", it takes another form.
    if (where === "here" && own !== refText(t.prefix, t.target)) return null;
    const { a } = t.target;
    if (t.target.kind === "cell") {
      const m = CELL.exec(own);
      if (m === null || Number(m[2]) !== a.row.n) return null;
      say(m[1] ?? "");
      name(a.row, where === "here", false);
      continue;
    }
    const { b } = t.target;
    const m = AREA.exec(own);
    if (m === null || Number(m[2]) !== a.row.n || Number(m[4]) !== b.row.n || a.row.abs !== b.row.abs) return null;
    say(m[1] ?? "");
    name(a.row, where === "here", false);
    say(m[3] ?? "");
    name(b.row, where === "here", true);
  }
  return { between, slots };
}

/** What a change of rows does beside moving them: the last row of a list whose ranges take the new rows in (rule 6). */
export interface RowChange extends LineChange {
  readonly grow: { readonly last: number } | null;
}

/** The formulas of one sheet through one change of rows. */
export class Carried {
  readonly #site: FormulaSite;
  readonly #change: RowChange;
  readonly #patterns = new Map<FormulaForm, Map<number, Pattern | null>>();

  constructor(site: FormulaSite, change: RowChange) {
    this.#site = site;
    this.#change = change;
  }

  /** The formula's text after the change; undefined where that is to be found out from its tokens. `text`: as it is stored. */
  through(form: FormulaForm, { row, col }: { readonly row: number; readonly col: number }, text: string): string | undefined {
    const p = this.#pattern(form, col, row, () => text);
    return p === null || written(p, (s) => valueOf(s, row)) !== text ? undefined : this.#moved(p, row);
  }

  /** Whether the formula of a cell only follows the cells it names, for one whose text its master holds. */
  isCarried(form: FormulaForm, { row, col }: { readonly row: number; readonly col: number }, text: () => string): boolean {
    const p = this.#pattern(form, col, row, text);
    return p !== null && this.#moved(p, row) !== undefined;
  }

  #pattern(form: FormulaForm, col: number, row: number, text: () => string): Pattern | null {
    if (this.#change.axis !== "row" || this.#change.moves !== undefined) return null;
    const by = this.#patterns.get(form) ?? new Map<number, Pattern | null>();
    this.#patterns.set(form, by);
    const had = by.get(col);
    if (had !== undefined) return had;
    const t = form.parsed ? tokenizeFormula(text()) : null;
    const made = t?.ok === true ? patternOf(t.tokens, row, this.#site, this.#change) : null;
    by.set(col, made);
    return made;
  }

  #moved(p: Pattern, row: number): string | undefined {
    const { at, delta, grow } = this.#change;
    const to = (n: number): number | null => {
      if (n < at) return n;
      if (delta < 0 && n < at - delta) return null;
      return n + delta > MAX_ROWS ? null : n + delta;
    };
    for (const [k, s] of p.slots.entries()) {
      const n = valueOf(s, row);
      if (!s.isHere) continue;
      const now = to(n);
      if (now === null) return undefined;
      if (!s.isEnd) continue;
      // A range that the change goes through, or that may grow with its list, has a new size.
      const first = valueOf(p.slots[k - 1] as Slot, row);
      if (now - n !== (to(first) ?? 0) - first) return undefined;
      const last = Math.max(now, to(first) ?? 0);
      if (delta > 0 && grow !== null && (last === grow.last || last - delta === grow.last)) return undefined;
    }
    return written(p, (s) => (s.isHere ? (to(valueOf(s, row)) ?? 0) : valueOf(s, row)));
  }
}

const valueOf = (s: Slot, row: number): number => (s.abs ? s.n : row + s.n);

function written({ between, slots }: Pattern, row: (s: Slot) => number): string {
  let out = between[0] ?? "";
  for (let k = 0; k < slots.length; k++) out += row(slots[k] as Slot) + (between[k + 1] ?? "");
  return out;
}
