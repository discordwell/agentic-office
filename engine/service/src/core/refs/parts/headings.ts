// A table's headings reworded, as typing over one does in Excel: the column takes the new name in the table's part, and
// every formula that names it, Berths[Paid to], in a cell, a name, a rule or a table, is spelled as it is named now.
import type { CellAt } from "@agentic-office/types";
import { printWith, refText, tokenizeFormula, type RefToken, type Tokens } from "../../formula/index.ts";
import { printStructured, readStructured, type StructuredReading } from "../../formula/structured.ts";
import type { TableModel, WorkbookModel } from "../../sml/index.ts";
import type { XmlSplice, XmlTokens } from "../../xml/index.ts";
import { attrSplice, childNamed, childrenNamed } from "../sheet-xml.ts";
import type { ColumnRename } from "../types.ts";

const fold = (s: string): string => s.toLowerCase();
const BROKEN = "#REF!";

/** What a reference reads of `table`; null for one that names another table or none. */
function readOf({ prefix, target }: RefToken, table: string): StructuredReading | null {
  const own = prefix === null && target.kind === "structured" && fold(target.table) === fold(table);
  return own ? readStructured(target.body) : null;
}

/** The formula with the renamed columns, and the table where it takes a name, spelled as they are named now. */
export function withHeadings(tokens: Tokens, { table, names, to, gone }: Pick<ColumnRename, "table" | "names" | "to" | "gone">): string {
  const now = (name: string | null): string | null => (name === null ? null : (names.get(fold(name)) ?? name));
  return printWith(tokens, (k) => {
    // The table by its name alone, =ROWS(Berths).
    if (to !== undefined && k.prefix === null && k.target.kind === "name" && fold(k.target.name) === fold(table)) return refText(null, { ...k.target, name: to });
    if (gone === "all" && k.prefix === null && k.target.kind === "name" && fold(k.target.name) === fold(table)) return BROKEN;
    const read = readOf(k, table);
    if (read === null || k.target.kind !== "structured") return null;
    if (gone === "all" || gone?.(read) === true) return BROKEN;
    const [column, toColumn] = [now(read.column), now(read.toColumn)];
    if (column === read.column && toColumn === read.toColumn) return to === undefined ? null : refText(null, { ...k.target, table: to });
    return refText(null, { ...k.target, ...(to === undefined ? {} : { table: to }), body: printStructured({ item: read.item, column, toColumn }) });
  });
}

/** The splices that give the table's columns their new names. */
export function headingSplices(t: XmlTokens, table: TableModel, c: ColumnRename): XmlSplice[] {
  const list = childNamed(t, t.root, "tableColumns");
  if (list === undefined || fold(table.name) !== fold(c.table)) return [];
  const own = c.to === undefined ? [] : [attrSplice(t, t.root, "name", c.to), attrSplice(t, t.root, "displayName", c.to)];
  return [
    ...own,
    ...childrenNamed(t, list, "tableColumn").flatMap((el, i) => {
      const now = c.names.get(fold(table.columns[i]?.name ?? ""));
      return now === undefined ? [] : [attrSplice(t, el, "name", now)];
    }),
  ];
}

/** The formula cells that name `table`; those that name a column `column` takes, where it is given. */
export function tableReaders(model: WorkbookModel, table: string, column?: (name: string) => boolean): CellAt[] {
  const reads = (stored: string): boolean => {
    if (!fold(stored).includes(fold(table))) return false;
    const t = tokenizeFormula(stored);
    if (!t.ok) return false;
    return t.tokens.list.some((k) => {
      const r = k.kind === "ref" ? readOf(k, table) : null;
      return r !== null && (column === undefined || [r.column, r.toColumn].some((x) => x !== null && column(x)));
    });
  };
  return model.sheets.flatMap((s) =>
    [...s.cells.rowNumbers()].flatMap((row) =>
      s.cells.row(row).flatMap((c) => (c.formula !== null && reads(c.formula.stored) ? [c.at] : [])),
    ),
  );
}
