// A first column that counts the rows from 0 under no heading, as pandas writes a table's index beside it: the rows' own
// names stand in the next columns, and nobody asked for the numbers. A grid of figures by the hour or the month has no
// such names, and its first column is its own.
import type { Finding } from "@agentic-office/service/ao/check";
import type { CellModel, SheetModel } from "@agentic-office/service/core/sml";
import { blocksOf } from "./book-columns.ts";
import { cellsOn } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** Rows from which on 0, 1, 2 is a count and no chance. */
const ROWS = 3;

const textOf = (c: CellModel | undefined): string => (c?.formula === null && c.input.kind === "text" ? c.input.s.trim() : "");
const isBare = (c: CellModel | undefined): boolean => c === undefined || (c.formula === null && c.input.kind === "empty") || /^Unnamed: \d+$/u.test(textOf(c));

/** The cells of a sheet's column that counts its rows; none where it has none. */
function counterOf(sheet: SheetModel): CellModel[] {
  const block = blocksOf(sheet);
  for (const head of new Set(sheet.cells.rowNumbers().map((r) => block(r)[0]))) {
    const last = block(head)[1];
    const names = sheet.cells.row(head).filter((c) => textOf(c) !== "" && !isBare(c));
    const [next] = names;
    if (next === undefined || names.length < 2 || last - head < ROWS || !isBare(sheet.cells.get(head, next.at.col - 1))) continue;
    const cells = Array.from({ length: last - head }, (_, k) => sheet.cells.get(head + 1 + k, next.at.col - 1));
    if (!cells.every((c, k) => c?.formula === null && c.input.kind === "number" && c.input.n === k)) continue;
    const isNamed = names.some(({ at }) => cells.every((_, k) => textOf(sheet.cells.get(head + 1 + k, at.col)) !== ""));
    if (isNamed) return cells.flatMap((c) => c ?? []);
  }
  return [];
}

/** The rows' counter of each sheet, but one that the old file had. */
export function rowCounters({ was, now }: BookLook): Finding[] {
  return now.model.sheets.flatMap((sheet): Finding[] => {
    const cells = counterOf(sheet);
    const old = was?.model.sheets.find((s) => s.name === sheet.name);
    if (cells.length === 0 || (old !== undefined && counterOf(old).length > 0)) return [];
    return [{
      key: `row counter ${sheet.name}`,
      at: cellsOn(sheet.name, cells.map((c) => c.at)),
      seen: "they count the rows from 0 under no heading, as pandas writes its index beside a table",
      fix: "Write the table without them (pandas: `index=False`), or give the column a heading that says what they are",
      rank: 2,
    }];
  });
}
