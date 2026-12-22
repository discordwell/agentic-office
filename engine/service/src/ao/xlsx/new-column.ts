// What a save's receipt says of the header and the formula an insert line gives its new column: the cells they went to
// and the formula as saved; where the formula names the new column by the letter another column had, that it reads the
// new one (core/refs/column-formula.ts) and the line to write for the other; and each other table the column goes
// through, one under the other, which is left without them, with the lines that fill it.
import { shownFormula, tokenizeFormula, translateFormula } from "../../core/formula/index.ts";
import { columnBlocks, ownRefs } from "../../core/refs/index.ts";
import type { CellModel, Region, WorkbookModel } from "../../core/sml/index.ts";
import { formatA1, type Area } from "@agentic-office/types";
import { anchored, mapped, origin } from "./changed.ts";
import type { SheetEdit } from "./edits.ts";
import { lineOp } from "./line-ops.ts";
import { linesMoved } from "./lines-moved.ts";
import { newLineFormula, numbersOf, ownSheet } from "./new-formula.ts";
import { cellKey } from "./sheet.ts";

type Insert = Extract<SheetEdit, { kind: "insert" }>;

/** Tables left without a new column's header that the receipt names after the first; past this many it counts them. */
const NAMED = 4;

/** The workbook before the save and after it, whose name of each sheet `named` gives, and the edits the save wrote. */
export interface Written {
  readonly before: WorkbookModel;
  readonly after: WorkbookModel;
  readonly edits: readonly SheetEdit[];
  readonly named: (sheet: string) => string;
}

interface Put {
  /** The table whose header row and data rows took them, as laid out, and each other the column goes through or beside. */
  readonly block: Region;
  readonly others: readonly Region[];
  /** The new columns, as the save leaves them. */
  readonly left: number;
  readonly right: number;
  /** The row of the header cell, when it holds the header the line gives. */
  readonly header: number | null;
  /** The rows that hold the formula, and what the first of them holds. */
  readonly filled: { readonly first: number; readonly last: number; readonly formula: string } | null;
  /** Where the save leaves a row; null when it deletes it. */
  readonly rowNow: (row: number) => number | null;
  readonly cell: (row: number, col?: number) => CellModel | undefined;
}

const rowsOf = ({ data }: Region): number[] =>
  Array.from({ length: Math.max(0, data.last - data.first + 1) }, (_, k) => data.first + k);

const at = (top: number, bottom: number, { left, right }: Pick<Area, "left" | "right">): string =>
  formatA1({ top, bottom, left, right }, null);

/** Where the save put the header and the formula of insert `e`; null for one that gives neither, or on no table. */
function putOf(x: Written, e: Insert): Put | null {
  if (e.axis !== "cols" || (e.header === null && e.formula === null)) return null;
  const sheet = x.before.sheets.find((s) => s.name === e.sheet);
  const now = x.after.sheets.find((s) => s.name === x.named(e.sheet));
  const moves = linesMoved(x.edits, e.sheet);
  const op = sheet === undefined ? null : lineOp(x.before, sheet, e, moves);
  if (sheet === undefined || now === undefined || op?.op !== "insert") return null;
  const [block, ...others] = columnBlocks(x.before, sheet, op);
  if (block === undefined) return null;
  const left = anchored(e.after, "cols", moves) + 1;
  const cell = (row: number, col = left): CellModel | undefined => now.cells.get(row, col);
  const rowNow = (row: number): number | null => mapped(row, "rows", moves);
  const head = block.headerRow === null ? null : rowNow(block.headerRow);
  const top = cell(head ?? 0)?.input;
  // A cell of the new column with a line of its own holds what that line gives.
  const own = new Set(x.edits.flatMap((o) => (o.kind === "set" && o.sheet === e.sheet && o.under?.axis === "cols" ? [o.at] : [])));
  const kept = rowsOf(block).flatMap((row) => (own.has(cellKey(row, e.after + 1)) ? [] : (rowNow(row) ?? [])));
  let [first, last] = [kept[0], kept.at(-1)];
  // The rows the save put in at either end are filled too.
  const added = (row: number): boolean => origin(row, "rows", moves) === null && cell(row)?.formula != null;
  while (first !== undefined && added(first - 1)) first--;
  while (last !== undefined && added(last + 1)) last++;
  const formula = first === undefined ? null : cell(first)?.formula;
  const past = e.after === block.range.right;
  return {
    block,
    others: others.filter((r) => r.headerRow !== null && (past || e.after !== r.range.right)),
    left,
    right: left + e.count - 1,
    header: head !== null && top?.kind === "text" && top.s === e.header ? head : null,
    filled:
      e.formula === null || first === undefined || last === undefined || formula == null
        ? null
        : { first, last, formula: `=${shownFormula(formula.stored)}` },
    rowNow,
    cell,
  };
}

/** After the words that a column went in: the cell its header went to and those its formula fills, as saved. */
export function columnPut(x: Written, e: SheetEdit): string {
  const put = e.kind === "insert" ? putOf(x, e) : null;
  if (e.kind !== "insert" || put === null) return "";
  const { header, filled } = put;
  const parts = [
    ...(header === null ? [] : [`${at(header, header, put)} → ${e.header}`]),
    ...(filled === null ? [] : [`${at(filled.first, filled.last, put)} filled with ${filled.formula}`]),
  ];
  return parts.length === 0 ? "" : `: ${parts.join(", ")}`;
}

/** Why a formula reads the new column by a letter another column had, with the line to write for the other. */
function ownLetter(x: Written, e: Insert, { block, filled, ...put }: Put): readonly string[] {
  if (e.formula === null || filled === null) return [];
  if (ownRefs(e.formula, e.sheet, { before: e.after + 1, count: e.count }, block).size === 0) return [];
  const cell = {
    kind: "set",
    sheet: e.sheet,
    at: cellKey(block.data.first, e.after + 1),
    value: e.formula,
    expect: null,
    departure: false,
    from: e.from,
    under: { axis: "cols", after: e.after },
  } as const;
  const read = newLineFormula(x.before, x.edits, cell, at(filled.first, filled.last, put));
  return read?.kind === "written" ? read.said : [];
}

/**
 * Whether a formula written for `block` reads the like in `other`: each column it names on their sheet has one header
 * in both, and it names no row there by a `$`, which would stay on the first's.
 */
function readsAlike(formula: string, sheet: string, block: Region, other: Region): boolean {
  const t = tokenizeFormula(formula.replace(/^=/u, ""));
  if (!t.ok) return false;
  const head = (r: Region, col: number): string | null =>
    r.columns.find((c) => c.col === col)?.header?.trim().toLowerCase() ?? null;
  return t.tokens.list.every((k) => {
    if (k.kind !== "ref" || !ownSheet(k, sheet)) return true;
    const g = k.target;
    const fixed = g.kind === "cell" ? g.a.row.abs : g.kind !== "area" || g.a.row.abs || g.b.row.abs;
    return !fixed && numbersOf(k, "cols").every((col) => head(block, col) === head(other, col));
  });
}

/** The other tables a new column goes through that it leaves empty, with the lines that fill the first of them. */
function leftWithout(x: Written, e: Insert, put: Put): readonly string[] {
  const { left, right, header, filled, rowNow, cell } = put;
  if (header === null && filled === null) return [];
  const empty = put.others.flatMap((r) => {
    const [top, first, last] = [r.headerRow ?? r.data.first, r.data.first, r.data.last].map(rowNow);
    if (top == null || first == null || last == null) return [];
    for (let row = top; row <= last; row++) if ((cell(row)?.input.kind ?? "empty") !== "empty") return [];
    return [{ r, top, first, last }];
  });
  const [one, ...more] = empty;
  if (one === undefined) return [];
  const moves = linesMoved(x.edits, e.sheet);
  const tableNow = (r: Region): string => {
    const cols = [r.range.left, r.range.right].map((n) => mapped(n, "cols", moves) ?? n);
    const rows = [r.headerRow ?? r.data.first, r.range.bottom].map((n) => rowNow(n) ?? n);
    const [l = 1, w = 1, t = 1, b = 1] = [...cols, ...rows];
    // The table that took the header has the new columns too, also at its edge.
    return at(t, b, r === put.block ? { left: Math.min(l, left), right: Math.max(w, right) } : { left: l, right: w });
  };
  const inside = e.after >= one.r.range.left && e.after < one.r.range.right;
  const what = [...(header === null ? [] : ["the header"]), ...(filled === null ? [] : ["the formula"])];
  const formula =
    filled === null || e.formula === null || !readsAlike(e.formula, e.sheet, put.block, one.r)
      ? null
      : (translateFormula(filled.formula.slice(1), { row: filled.first, col: left }, { row: one.first, col: left })?.text ?? null);
  const heads = header === null ? [] : Array.from({ length: e.count }, (_, k) => `\`${cellKey(one.top, left + k)}: ${e.header}\``);
  const lines = [...heads, ...(formula === null ? [] : [`\`${at(one.first, one.last, put)}: =${formula}\``])];
  const mend =
    filled !== null && formula === null
      ? `give it a header on \`${cellKey(one.top, left)}: …\`, and its rows what they hold`
      : `for ${what.length === 1 ? "it" : "them"} there too, write ${lines.join(", ").replace(/, ([^,]*)$/u, " and $1")}`;
  const rest = more.slice(0, NAMED).map((m) => at(m.top, m.last, put));
  const others = more.length > NAMED ? `, and in ${more.length - NAMED} tables more` : "";
  return [
    `${e.from.file} line ${e.from.lines[0] ?? 0}: ${what.join(" and ")} went to the table in ${tableNow(put.block)} alone, and ${at(one.top, one.last, put)} ${inside ? "of" : "beside"} the table in ${tableNow(one.r)} is empty: ${mend}${rest.length === 0 ? "" : `; ${rest.join(", ")} ${rest.length === 1 ? "is" : "are"} empty in the same way${others}`}`,
  ];
}

/**
 * The receipt's lines on each new column's header and formula: a reference that reads the new column by a letter
 * another column had, and the tables the column goes through that got neither.
 */
export function newColumns(x: Written): string[] {
  return x.edits.flatMap((e) => {
    const put = e.kind === "insert" ? putOf(x, e) : null;
    return e.kind !== "insert" || put === null ? [] : [...ownLetter(x, e, put), ...leftWithout(x, e, put)];
  });
}
