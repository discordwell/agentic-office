// The engine's names for a table's columns. IronCalc reads no column whose name a formula writes with ' before a mark,
// Bills[Order '#], nor one with a line break: in the package the engine loads each such column has a plain stand-in, in
// its table and in every formula that names it.
import { printStructured } from "../formula/structured.ts";
import { tokenizeFormula } from "../formula/index.ts";
import { withHeadings } from "../refs/parts/headings.ts";
import type { TableModel, WorkbookModel } from "../sml/index.ts";

const fold = (s: string): string => s.toLowerCase();
/** Whether a formula writes the name as it is, on one line. */
const plain = (name: string): boolean =>
  !/[\t\n\r]/u.test(name) &&
  printStructured({ item: "data", column: name, toColumn: null }) === `[${name}]`;

export class PlainColumns {
  /** Each table with such columns: their stand-ins by the names they have, folded. */
  readonly #tables: readonly { readonly table: string; readonly names: ReadonlyMap<string, string> }[];

  constructor(model: WorkbookModel) {
    this.#tables = model.sheets.flatMap((s) => s.tables).flatMap((t) => {
      const taken = new Set(t.columns.map((c) => fold(c.name)));
      const names = new Map<string, string>();
      let n = 0;
      for (const c of t.columns) {
        if (plain(c.name)) continue;
        do n++;
        while (taken.has(`plain${n}`));
        names.set(fold(c.name), `plain${n}`);
      }
      return names.size === 0 ? [] : [{ table: t.name, names }];
    });
  }

  /** The names of the table's columns, as the engine reads them. */
  of(t: TableModel): string[] {
    const names = this.#tables.find((x) => x.table === t.name)?.names;
    return t.columns.map((c) => names?.get(fold(c.name)) ?? c.name);
  }

  /** The formula with those columns named so. */
  formula(text: string): string {
    if (this.#tables.length === 0 || !text.includes("[")) return text;
    return this.#tables.reduce((now, x) => {
      const t = fold(now).includes(fold(x.table)) ? tokenizeFormula(now) : null;
      return t?.ok === true ? withHeadings(t.tokens, x) : now;
    }, text);
  }
}
