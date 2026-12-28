// Rows written right under a list's last row made rows of it (join_rows): the change is where it moves no line, and
// every holder grows the spans of exactly the list's rows, or of its header and them, as rule 6 grows them for rows an
// insert puts there. A merge down the list stays, as the rows hold cells of their own that it would hide, and so does
// a formula the op keeps.
import type { RefusalReason, StructureFact } from "@agentic-office/contracts";
import { formatA1, MAX_ROWS, type CellAt, type JoinRows, type OpId } from "@agentic-office/types";
import type { SheetModel } from "../sml/index.ts";
import { invalid, lineSheet } from "./guards.ts";
import { readersOf } from "./readers.ts";
import { NOWHERE } from "./span.ts";
import { applyChange } from "./step.ts";
import type { HolderBook, HolderChange } from "./types.ts";
import type { PartEdit } from "../opc/index.ts";

export interface JoinDone {
  readonly book: HolderBook;
  readonly edits: readonly PartEdit[];
  /** The formula cells whose text grew, which the effect declares. */
  readonly grown: readonly CellAt[];
  /** The formulas whose value the rows may change. */
  readonly seeds: readonly CellAt[];
  readonly fact: StructureFact;
}

const changeOf = (op: JoinRows, id: OpId, index: number, filter: boolean): HolderChange => ({
  sheet: op.sheet,
  axis: "row",
  at: NOWHERE,
  delta: op.count,
  grow: {
    first: op.list.top,
    last: op.list.bottom,
    cols: [op.list.left, op.list.right],
    ...(op.headed ? { header: op.list.top - 1 } : {}),
    ...(filter ? { filter } : {}),
  },
  op: id,
  index,
  keep: new Set((op.keep ?? []).map((k) => `${String(k.sheet)}!${k.row},${k.col}`)),
});

function what(sheet: SheetModel, op: JoinRows): string {
  const [first, last] = [op.list.bottom + 1, op.list.bottom + op.count];
  const rows = first === last ? `row ${first} joined` : `rows ${first} to ${last} joined`;
  return `${sheet.name} ${rows} the list right above, ${formatA1(op.list, null)}`;
}

/** One join on the book: its next state, or why it cannot be made; `filter`: DocPolicy.filterTakesRows. */
export function joinRows(
  book: HolderBook,
  op: JoinRows,
  id: OpId,
  index: number,
  filter: boolean,
): JoinDone | { readonly refused: RefusalReason } {
  const most = MAX_ROWS - op.list.bottom;
  if (!Number.isInteger(op.count) || op.count < 1 || op.count > most)
    return { refused: invalid(`ops[${index}].count`, `${op.count} rows`, `1 to ${most}`) };
  const c = changeOf(op, id, index, filter);
  const sheet = lineSheet(book.model, c);
  if ("code" in sheet) return { refused: sheet };
  const seeds = readersOf(book, c);
  const s = applyChange(book, c);
  if ("refused" in s) return s;
  const { widened, cells, edits } = s.rewritten;
  if (edits.length === 0) return { refused: { code: "no_change", index, why: "same_text" } };
  return {
    book: s.book,
    edits: s.edits,
    grown: cells.filter((x) => x.grown).map((x) => x.at),
    seeds: [...seeds, ...cells.filter((x) => x.seed).map((x) => x.at)],
    fact: {
      op: id,
      what: what(sheet, op),
      moved: "no row moved",
      rewritten: { formulas: 0, names: 0, ranges: 0, tables: 0, keptParts: 0 },
      rewrites: [],
      widened: widened.map((w) => ({ at: w.at, from: w.from, to: w.to })),
      removed: [],
      facts: [],
    },
  };
}
