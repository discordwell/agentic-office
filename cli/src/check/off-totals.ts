// The typed total of a table that a change put into a Word file, onto a slide or on a PDF's page, where its rows do not come to it; and
// there and in a workbook a typed figure that is not what the others of its row make, as it is in the other rows. Of a
// table that stood there the change itself is told: a total that was right and no longer is.
import { bodyWords, cut, every, offRows, offTotals, printedTables, sheetsNow, tableRows, type DeckRead, type Finding, type OffRows, type OffTotal } from "@agentic-office/service/ao/check";
import { isFilled, regionsOf } from "@agentic-office/service/core/regions";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { cellsOn } from "./book-places.ts";
import type { BookLook, DeckLook, PdfLook, WordLook } from "./parts.ts";

type Rows = readonly (readonly string[])[];
/** A table, and where a reader finds it. */
interface Table {
  readonly at: string;
  readonly rows: Rows;
}

const headOf = ({ rows }: Table): string => (rows[0] ?? []).join(" | ");

const lineOf = (at: string, { row, says, comes, without }: OffTotal): Finding => ({
  key: `sum of a new table ${row} ${says}`,
  at: `${at} ("${cut(row)}")`,
  seen: `"${says}" is not the sum of the rows above it, which come to ${comes}${without === null ? "" : `, and to ${says} without "${cut(without)}"`}`,
  fix: "Put right the one that is wrong, or say in your reply what else the total counts or leaves out",
  rank: 1,
});

function rowsOff(at: string, { rows, by, made, kept, isRounded }: OffRows): Finding[] {
  const [first] = rows;
  if (first === undefined) return [];
  const [there, here] = rows.length === 1 ? [`the ${kept} other rows`, "not here"] : [`${kept} rows`, `not in ${rows.length} others, here the first`];
  return [{
    key: `row of a new table ${made} ${rows.map((r) => `${r.of} ${r.says}`).join(" ")}`,
    at,
    seen: `"${cut(made)}" is ${by} in ${there}, and ${here}: ${first.of} makes ${first.makes}, not ${first.says}${isRounded ? ", as figures do that were added up before they were rounded" : ""}`,
    fix: isRounded ? "Add the figures up as they stand there, or say in your reply that some are a last digit apart" : "Put right the one that is wrong, or say in your reply what else is in it",
    rank: 1,
  }];
}

/** Whether a row is "Total of all costs" under the three largest: a larger table ends in that amount, and the row says more than "Total". */
const isOfAll = ({ row, says }: OffTotal, own: Table, tables: readonly Table[]): boolean =>
  /\p{L}\P{L}+\p{L}/u.test(row.split(" | ")[0] ?? "") &&
  tables.some(({ rows }) => rows.length > own.rows.length && rows.at(-1)?.some((c) => c.trim() === says) === true);

/** `all`: the tables of the new file that a total may be found in. */
function newTotals(was: readonly Table[], now: readonly Table[], all = (): readonly Table[] => now): Finding[] {
  const had = new Set(was.map(headOf));
  return now.filter((t) => !had.has(headOf(t))).flatMap((t) => [
    ...offTotals(t.rows).filter((x) => !isOfAll(x, t, all())).map((x) => lineOf(t.at, x)),
    ...offRows(t.rows).flatMap((x) => rowsOff(`${t.at} ("${cut((t.rows[x.rows[0]?.row ?? 0] ?? []).join(" | "))}")`, x)),
  ]);
}

/** A typed cell as a row of a table tells it; "" for a formula's, and for a number of more decimals than two, which shows rounded. */
function typedText(c: CellModel | undefined): string {
  if (c === undefined || !isFilled(c)) return "";
  if (c.input.kind === "text") return c.input.s;
  return c.input.kind === "number" && Math.abs(c.input.n * 100 - Math.round(c.input.n * 100)) < 1e-6 ? String(Number(c.input.n.toFixed(2))) : "=";
}
/** The lists of a sheet as tables of what was typed. */
function listsOf(sheet: SheetModel, model: WorkbookModel): { readonly rows: Rows; readonly at: (row: number, col: number) => { readonly row: number; readonly col: number } }[] {
  if (sheet.kind !== "worksheet" || sheet.state !== "visible") return [];
  return regionsOf(sheet, model).flatMap(({ headerRow, range, data }) => {
    if (headerRow === null) return [];
    // Down to the first empty row: what stands below it may be another table.
    const filled = new Set(sheet.cells.rowNumbers().filter((r) => sheet.cells.row(r).some(isFilled)));
    const own = Array.from({ length: data.last - data.first + 1 }, (_, k) => data.first + k);
    const end = own.findIndex((r) => !filled.has(r));
    const numbers = [headerRow, ...(end < 0 ? own : own.slice(0, end))];
    const rows = numbers.map((r) => Array.from({ length: range.right - range.left + 1 }, (_, k) => typedText(sheet.cells.get(r, range.left + k))));
    return [{ rows, at: (row, col) => ({ row: numbers[row] ?? headerRow, col: range.left + col }) }];
  });
}
/** Of the sheets that are new. */
export function offRowsInBook({ was, now }: Pick<BookLook, "was" | "now">): Finding[] {
  const stood = new Set(was === null ? [] : sheetsNow(was.model, now.model).values());
  return now.model.sheets.filter((s) => !stood.has(s)).flatMap((sheet) =>
    listsOf(sheet, now.model).flatMap(({ rows, at }) => offRows(rows).flatMap((x) => rowsOff(cellsOn(sheet.name, x.rows.map((r) => at(r.row, r.column))), x))),
  );
}

/** Whether no line on a new table names the total already: a table under other headings is another one there, and the same one here. */
export const notSummed = (told: readonly Finding[]) => ({ key, at, seen }: Finding): boolean => {
  const shows = key.startsWith("untrue sum ") ? /^"([^"]*)" was the sum/u.exec(seen)?.[1] : undefined;
  return shows === undefined || !told.some((t) => t.at === at && t.seen.startsWith(`"${shows}" is not the sum`));
};

const inWord = (doc: WordLook["now"]): Table[] => tableRows(doc).map((rows) => ({ at: "a table's row", rows }));
export const offTotalsInWord = ({ was, now }: Pick<WordLook, "was" | "now">): Finding[] => newTotals(was === null ? [] : inWord(was), inWord(now));

const inDeck = ({ deck }: DeckRead): Table[] =>
  deck.slides.flatMap((s, i) => every(s.pieces).flatMap((p) => (p.table === null || p.hidden ? [] : [{ at: `slide ${i + 1}`, rows: p.table.rows.map((r) => r.cells.map((c) => bodyWords(c.text))) }])));
export const offTotalsInDeck = ({ was, now }: Pick<DeckLook, "was" | "now">): Finding[] => newTotals(was === null ? [] : inDeck(was), inDeck(now));

export const offTotalsInPdf = ({ was, now }: PdfLook): Finding[] => newTotals(was === null ? [] : printedTables(was), printedTables(now), () => printedTables(now, true));
