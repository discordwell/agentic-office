// The header row of a table holds its columns' names as texts, as Format as Table leaves it: Excel repairs a file where a
// cell of that row is a number, or a text with spaces the name has not, by taking the table out. So a heading of a new
// table that is a number, a date or a formula becomes the text it shows, and one with spaces round it loses them; and so
// do the numbers and the spaces an earlier version of ao left in the headings of the tables it made.
import type { CellValue, RefusalReason } from "@agentic-office/contracts";
import { formatA1, type CellAt, type PartName, type XfIndex } from "@agentic-office/types";
import type { PartEdit } from "../opc/index.ts";
import { written } from "../refs/step.ts";
import { valueOf } from "../regions/grid.ts";
import { StringTable, writeCells } from "../sheet-write/index.ts";
import type { WorkbookModel } from "../sml/index.ts";
import { readOnlyWhy } from "./guards.ts";
import type { SheetDraft } from "./types.ts";

export interface HeadingText {
  readonly at: CellAt;
  /** The table it heads a column of. */
  readonly table: string;
  readonly text: string;
  readonly xf: XfIndex;
  /** What the cell showed, and its formula, "=B1+1"; null for a value. */
  readonly had: CellValue["kind"] | "empty";
  readonly formula: string | null;
  /** It is the name but for spaces round it. */
  readonly spaces: boolean;
}
export interface HeadingTexts {
  readonly book: SheetDraft;
  readonly parts: readonly PartName[];
  readonly texts: readonly HeadingText[];
}

/** The headings of the workbook's tables that are not their columns' names, each with what it is; one of an array left out. */
const headingsOff = (model: WorkbookModel): (HeadingText & { readonly part: PartName })[] =>
  model.sheets.flatMap((s) =>
    s.tables.flatMap((x) =>
      !x.header
        ? []
        : x.columns.flatMap(({ name }, k) => {
            const at = { sheet: s.key, row: x.range.top, col: x.range.left + k };
            const c = s.cells.get(at.row, at.col);
            if (c === undefined || readOnlyWhy(c) !== null || (c.input.kind === "text" && c.input.s === name)) return [];
            const formula = c.input.kind === "formula" ? c.input.text : null;
            const spaces = c.input.kind === "text" && c.input.s.trim() === name;
            return [{ at, xf: c.xf, part: x.part, table: x.name, text: name, had: valueOf(c)?.kind ?? "empty", formula, spaces }];
          }),
    ),
  );

const left = (h: HeadingText): boolean => h.had === "number" || h.spaces;

/** The headings of the workbook's tables that are numbers or have spaces round them which their columns' names have not. */
export const strayHeadings = (model: WorkbookModel): HeadingText[] => headingsOff(model).filter(left);

/** The book with the headings of the tables in the parts `made` written as their columns' names, where they are not these; and with `all`, each table's that an earlier version left so. */
export function headingTexts(book: SheetDraft, made: ReadonlySet<PartName>, all: boolean): HeadingTexts | RefusalReason {
  const texts = headingsOff(book.model).filter((h) => made.has(h.part) || (all && left(h)));
  if (texts.length === 0) return { book, parts: [], texts };
  const strings = new StringTable(book.doc, book.model);
  const changes = texts.map((h) => ({ at: h.at, content: { kind: "text" as const, s: h.text } }));
  const cells = writeCells(book.doc, book.model, changes, strings);
  const shared = strings.edit();
  const edits: PartEdit[] = shared === null ? cells : [...cells, shared];
  const next = written(book, edits, "table_headings");
  return "code" in next ? next : { book: next, parts: edits.map((e) => e.part), texts };
}

/** One as the receipt says it, "C1 (was =B1+1)". */
export function headingSaid({ at, formula, spaces }: HeadingText): string {
  const cell = formatA1({ top: at.row, bottom: at.row, left: at.col, right: at.col }, null);
  if (formula !== null) return `${cell} (was ${formula})`;
  return spaces ? `${cell} (without the spaces round it)` : cell;
}
