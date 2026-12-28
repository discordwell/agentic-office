// The formulas down a list through a change of rows: one text with other row numbers in it, moved for each by the numbers
// alone (rows-named.ts). Another formula is taken for one of them where its text is that one's with its own rows, and what a
// number does not decide goes the long way (shift.ts).
import { MAX_ROWS } from "@agentic-office/types";
import type { FormulaForm } from "./forms.ts";
import { isWrittenIn, rowPattern, slotRow, writtenWith, type RowPattern } from "./rows-named.ts";
import { placement, type FormulaSite, type LineChange } from "./shift.ts";
import { tokenizeFormula } from "./tokens.ts";

interface Pattern extends RowPattern {
  /** By slot, whether its row is one of the sheet that changes. */
  readonly isHere: readonly boolean[];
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
    return p === null || !isWrittenIn(p, row, text) ? undefined : this.#moved(p, row);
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
    const made = this.#patternOf(form, row, text);
    by.set(col, made);
    return made;
  }

  #patternOf(form: FormulaForm, row: number, text: () => string): Pattern | null {
    const t = form.parsed ? tokenizeFormula(text()) : null;
    if (t?.ok !== true) return null;
    // A reference over several sheets, or into one that is not there, is for the shifter to judge.
    if (t.tokens.list.some((k) => k.kind === "ref" && typeof placement(k, this.#site, this.#change) !== "string")) return null;
    const p = rowPattern(t.tokens, row);
    if (p === null) return null;
    const isHere = p.slots.map((s) => placement(s.of, this.#site, this.#change) === "here");
    // One that moves is printed anew: written otherwise, as "a1", it takes another form. Of a range, both ends move alike.
    if (p.slots.some((s, k) => (isHere[k] === true && !s.isPrinted) || (s.isEnd && s.abs !== p.slots[k - 1]?.abs))) return null;
    return { ...p, isHere };
  }

  #moved(p: Pattern, row: number): string | undefined {
    const { at, delta, grow } = this.#change;
    const to = (n: number): number | null => {
      if (n < at) return n;
      if (delta < 0 && n < at - delta) return null;
      return n + delta > MAX_ROWS ? null : n + delta;
    };
    const rows: number[] = [];
    for (const [k, s] of p.slots.entries()) {
      const n = slotRow(s, row);
      const now = p.isHere[k] === true ? to(n) : n;
      if (now === null) return undefined;
      rows.push(now);
      if (!s.isEnd || p.isHere[k] !== true) continue;
      // A range that the change goes through, or that may grow with its list, has a new size.
      const [first, was] = [rows[k - 1] ?? 0, slotRow(p.slots[k - 1] ?? s, row)];
      if (now - n !== first - was) return undefined;
      // One written from its lower end up is written from the upper one down where it moves.
      if (n < was) return undefined;
      const last = Math.max(now, first);
      if (delta > 0 && grow !== null && (last === grow.last || last - delta === grow.last)) return undefined;
    }
    return writtenWith(p, (_, k) => rows[k] ?? 0);
  }
}
