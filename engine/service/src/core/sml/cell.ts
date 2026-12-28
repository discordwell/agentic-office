// A cell of a file as it is asked for: it says where it stands, and makes its value, its formula and what that names out
// of the columns of its piece when somebody reads them. A copy of one is made by cellWith: { ...cell } finds nothing.
import type { CellAt, XfIndex } from "@agentic-office/types";
import { later } from "../later.ts";
import type { CellInput, CellModel, CellRole, CellValue, FormulaInfo } from "./model.ts";

/** A cell like another but for what `but` says. */
export const cellWith = (c: CellModel, but: Partial<CellModel>): CellModel => ({
  at: c.at,
  input: c.input,
  cached: c.cached,
  xf: c.xf,
  formula: c.formula,
  cm: c.cm,
  vm: c.vm,
  rich: c.rich,
  role: c.role,
  ...but,
});

/** What a piece of a sheet's rows says of its cells, by their places. */
export interface CellSource {
  value(n: number): CellValue | null;
  xfOf(n: number): XfIndex;
  metaOf(n: number): { readonly cm: number | null; readonly vm: number | null } | undefined;
  isRich(n: number): boolean;
  formula(n: number, at: CellAt): FormulaInfo;
  shown(n: number, f: FormulaInfo): string;
  role(n: number, at: CellAt): CellRole;
}

const EMPTY: CellInput = { kind: "empty" };

/** A formula as the formula bar shows it, by which it is read once more. */
function typed(make: () => string): CellInput {
  const text = later(make);
  return {
    kind: "formula",
    get text() {
      return text();
    },
  };
}

export class FileCell implements CellModel {
  readonly #of: CellSource;
  readonly #n: number;
  readonly #isFormula: boolean;
  readonly #at: CellAt;
  // Each is made as it is first read. What a formula names may be a hundred times the cell, and is let go of.
  #cached: CellValue | null | undefined;
  #formula: FormulaInfo | undefined;
  #input: CellInput | undefined;

  constructor(of: CellSource, n: number, at: CellAt, isFormula: boolean) {
    this.#of = of;
    this.#n = n;
    this.#at = at;
    this.#isFormula = isFormula;
  }

  get at(): CellAt {
    return this.#at;
  }

  get cached(): CellValue | null {
    return this.#cached === undefined ? (this.#cached = this.#of.value(this.#n)) : this.#cached;
  }

  get formula(): FormulaInfo | null {
    return this.#isFormula ? (this.#formula ??= this.#of.formula(this.#n, this.#at)) : null;
  }

  get input(): CellInput {
    return (this.#input ??= this.#isFormula ? typed(() => this.#of.shown(this.#n, this.formula as FormulaInfo)) : this.#held());
  }

  /** What stands in the cell; a member of another cell's formula holds a result and no input. */
  #held(): CellInput {
    const { role, cached } = this;
    return (role !== "own" && role !== "pivot_cell") || cached === null ? EMPTY : cached;
  }

  get xf(): XfIndex {
    return this.#of.xfOf(this.#n);
  }

  get cm(): number | null {
    return this.#of.metaOf(this.#n)?.cm ?? null;
  }

  get vm(): number | null {
    return this.#of.metaOf(this.#n)?.vm ?? null;
  }

  get rich(): boolean {
    return this.#of.isRich(this.#n);
  }

  get role(): CellRole {
    return this.#of.role(this.#n, this.#at);
  }

  /** Forgets what was made of the formula: it is made again as it is asked for. */
  letGo(): void {
    this.#formula = undefined;
    this.#input = undefined;
    this.#cached = undefined;
  }

  toJSON(): CellModel {
    return cellWith(this, {});
  }
}
