// The columns a save put in a table whose headings still read Column1, the name such a column takes until it is given its
// own: a person who opens the file sees the word at the head of the list.
import { formatA1, quoteSheet } from "@agentic-office/types";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";

export interface Unnamed {
  readonly sheet: SheetModel;
  readonly table: string;
  /** The headings' cells, "D1". */
  readonly cells: readonly string[];
  /** The first one's name. */
  readonly name: string;
}

export function unnamedColumns(before: WorkbookModel, after: WorkbookModel): Unnamed[] {
  const had = new Set(before.sheets.flatMap((s) => s.tables).flatMap((t) => t.columns.map((c) => `${t.part} ${c.id}`)));
  return after.sheets.flatMap((sheet) =>
    sheet.tables.flatMap((t): Unnamed[] => {
      const known = before.sheets.some((s) => s.tables.some((x) => x.part === t.part));
      const fresh = t.columns.flatMap((c, i) => {
        const named = !known || !t.header || !/^Column\d+$/u.test(c.name) || had.has(`${t.part} ${c.id}`);
        const [row, col] = [t.range.top, t.range.left + i];
        return named ? [] : [{ name: c.name, at: formatA1({ top: row, bottom: row, left: col, right: col }, null) }];
      });
      const [first] = fresh;
      return first === undefined ? [] : [{ sheet, table: t.name, cells: fresh.map((f) => f.at), name: first.name }];
    }),
  );
}

/** What stands there, and what to write, as the receipt and the handing over say it. */
export function unnamedSaid({ table, cells, name }: Unnamed): { readonly seen: string; readonly how: string } {
  const n = cells.length;
  if (n === 1) return { seen: `the new column of table ${table} is headed "${name}"`, how: "write its heading there" };
  return { seen: `${n} new columns of table ${table} are headed "${name}" and on`, how: "write their headings there" };
}

/** The receipt's line on it. */
export function unnamedLine(u: Unnamed): string {
  const { seen, how } = unnamedSaid(u);
  const them = u.cells.length === 1 ? "it" : "them";
  return `${quoteSheet(u.sheet.name)}!${u.cells.join(", ")}: ${seen}, as nothing named ${them}: ${how}`;
}
