// The formula an insert line gives its new column is filled from the first row of the list down. Written for another
// row of it, as `=B3*C3` for a list from row 2, it would read a row off on every row, with nothing to show it but the
// figures: it is filled as its own row has it, `=B2*C2` in row 2, and the receipt says so. A formula that names two rows,
// as the row above, or a cell alone, as the next row's, stays as written. One for an empty row under the list, which
// reads nothing on every row, is not written.
import { tokenizeFormula, translateFormula, type RefToken } from "../../core/formula/index.ts";
import { columnBlocks } from "../../core/refs/index.ts";
import { isFilled } from "../../core/regions/index.ts";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import type { Problem, SheetEdit } from "./edits.ts";
import { lineOp } from "./line-ops.ts";
import { numbersOf, ownSheet } from "./new-formula.ts";

type Insert = Extract<SheetEdit, { kind: "insert" }>;

/** The rows a reference names with no `$`, which go down with the formula. */
function loose({ target: g }: RefToken): number[] {
  const corners = g.kind === "cell" ? [g.a.row] : g.kind === "area" ? [g.a.row, g.b.row] : g.kind === "rows" ? [g.a, g.b] : [];
  return corners.flatMap((c) => (c.abs ? [] : [c.n]));
}

/** The one row a formula reads on its own row, and the columns of the sheet it reads there; null for any other. */
function rowRead(formula: string, sheet: string): { readonly row: number; readonly cols: readonly number[] } | null {
  const t = tokenizeFormula(formula);
  const refs = t.ok ? t.tokens.list.filter((k): k is RefToken => k.kind === "ref") : [];
  const rows = new Set(refs.flatMap(loose));
  const own = refs.filter((k) => ownSheet(k, sheet) && loose(k).length > 0);
  const [row] = rows;
  // The reference alone, `=B3`, is another row's cell.
  if (row === undefined || rows.size > 1 || own.length === 0 || (t.ok && t.tokens.list.length === 1)) return null;
  return { row, cols: own.flatMap((k) => numbersOf(k, "cols")) };
}

interface FromFirst {
  readonly formula: string;
  readonly why: string;
  /** The row it was written for is one of the list's. */
  readonly reads: boolean;
}

/** The formula of insert `e` as the first row of its list has it, what is said of that, or why it is not written. */
function fromFirst(model: WorkbookModel, s: SheetModel, e: Insert, edits: readonly SheetEdit[]): FromFirst | null {
  if (e.axis !== "cols" || e.formula === null) return null;
  const text = e.formula.replace(/^=/u, "");
  const read = rowRead(text, e.sheet);
  const op = lineOp(model, s, e, edits);
  if (read === null || op?.op !== "insert") return null;
  const blocks = columnBlocks(model, s, op);
  if (blocks.some((b) => b.data.first === read.row)) return null;
  const its = blocks.find((b) => read.row > b.data.first && read.row <= b.data.last);
  const nothing = read.cols.every((col) => !isFilled(s.cells.get(read.row, col)));
  const block = its ?? (nothing ? blocks.find((b) => read.row > b.data.last) : undefined);
  if (block === undefined) return null;
  const { first } = block.data;
  const to = translateFormula(text, { row: read.row, col: e.after + 1 }, { row: first, col: e.after + 1 });
  if (to === null || to.offGrid) return null;
  const formula = `=${to.text}`;
  const why =
    its === undefined
      ? `\`${e.formula}\` reads row ${read.row}, which holds nothing: a new column's formula is written for the first row of the list, row ${first}, as \`formula ${formula}\``
      : `\`${e.formula}\` was written for row ${read.row}, and a new column's formula goes in from the first row of the list, row ${first}: it went in as \`${formula}\` there, so that each row reads its own. For one that reads another row, change the column's formula in the file as laid out now`;
  return { formula, reads: its !== undefined, why };
}

/** A save's edits with each new column's formula as its list's first row has it; `problems` and `notes` take what is said. */
export function fromFirstRow(model: WorkbookModel, edits: readonly SheetEdit[], problems: Problem[], notes: string[]): SheetEdit[] {
  return edits.flatMap((e): SheetEdit[] => {
    const s = e.kind === "insert" ? model.sheets.find((x) => x.name === e.sheet) : undefined;
    if (e.kind !== "insert" || s === undefined) return [e];
    const its = fromFirst(model, s, e, edits.filter((x) => "sheet" in x && x.sheet === e.sheet));
    if (its === null) return [e];
    const line = e.from.lines[0] ?? null;
    if (!its.reads) {
      problems.push({ file: e.from.file, line, text: e.from.after, why: its.why });
      return [];
    }
    notes.push(`${e.from.file} line ${line ?? 0}: ${its.why}`);
    return [{ ...e, formula: its.formula }];
  });
}
