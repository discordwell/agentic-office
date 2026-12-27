// A cell of a column of formulas that does not do as the column does, as a script leaves one whose count of rows is one
// off or that wrote over it: a formula that reads the row above or under its own, one that alone reads other cells than
// those round it, or a typed number among them. Nothing on the sheet shows it. Named only where many like ones make it
// sure, and never where the cell has a note or a look of its own, by which a person marks what is so on purpose; a
// formula whose words or typed figures differ, as a rate that changed, is a person's too.
import { isTotal, rowsNow, sheetsNow, wordsBeside, type Finding } from "@agentic-office/service/ao/check";
import { shownFormula, translateFormula } from "@agentic-office/service/core/formula";
import { isFilled } from "@agentic-office/service/core/regions";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { formatA1 } from "@agentic-office/types";
import { blocksOf, oldOf } from "./book-columns.ts";
import { cellsOn } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** Formulas alike in the column that make one that differs sure. */
const LIKE = 10;
/** Those that do for the formula of a row put to them that has its own figures and reads another row's. */
const FEW = 4;

/** Each reference of a relative form whose row no $ holds, "R[-1]C[-2]" of "=R[-1]C[-2]*R2C5": its row's distance, and its column. */
const REF = /(?<![\p{L}\p{N}_.\]])R(?:\[(-?\d+)\])?(C(?:\[-?\d+\]|\d+)?)(?![\p{L}\p{N}_.(])/gu;
const rowsOf = (form: string): number[] => [...form.matchAll(REF)].map((m) => Number(m[1] ?? 0));
/** The form with each such reference `by` rows further down. */
const moved = (form: string, by: number): string =>
  form.replace(REF, (_, row: string | undefined, col: string) => {
    const to = Number(row ?? 0) + by;
    return `R${to === 0 ? "" : `[${to}]`}${col}`;
  });
/** The form without the cells it reads: two alike do the same with other cells. */
const doing = (form: string): string => form.replace(REF, "?");

interface Formula {
  readonly cell: CellModel;
  readonly stored: string;
  readonly form: string;
}
const formulaOf = (c: CellModel | undefined): Formula | null =>
  c === undefined || c.formula === null || !c.formula.parsed || c.formula.spill !== null || c.formula.dataTable !== null ? null : { cell: c, stored: c.formula.stored, form: c.formula.relative };

/** What a cell holds, wherever it stands: its formula's relative form, or its typed value. */
const holds = (c: CellModel | undefined): string | null => (c === undefined || !isFilled(c) ? null : (formulaOf(c)?.form ?? JSON.stringify(c.input)));

/** How many rows a form stands off `right`, which reads its own row; null where it is not that form moved. */
function offBy(form: string, right: string): number | null {
  const [is, own] = [rowsOf(form), rowsOf(right)];
  const by = (is[0] ?? 0) - (own[0] ?? 0);
  return by !== 0 && is.length === own.length && own.includes(0) && moved(right, by) === form ? by : null;
}

/** Whether a form is `right`, which reads its own row alone, with some of its cells in other rows. */
function partlyOff(form: string, right: string): boolean {
  const by = rowsOf(form);
  return by.includes(0) && by.some((n) => n !== 0) && form.replace(REF, (_, _row, col: string) => `R${col}`) === right;
}

type Kind = "row" | "cells" | "typed";
interface Odd {
  readonly cell: CellModel;
  readonly kind: Kind;
  /** The rows it stands off its own, for kind "row". */
  readonly by: number;
  /** A formula like the ones round it, and how many they are; it read so itself before where null. */
  readonly like: Formula;
  readonly count: number | null;
}

/** Whether a cell is marked as one of its own: a note in its row, or a colour that none of its column's others has. */
function isMarked(model: WorkbookModel, sheet: SheetModel, c: CellModel, others: readonly Formula[]): boolean {
  const colours = (x: CellModel): string => `${String(model.styles.classOf(x.xf)?.fill)} ${model.styles.classOf(x.xf)?.font.color ?? "000000"}`;
  return sheet.notes.some((n) => n.at.row === c.at.row) || !others.some((o) => colours(o.cell) === colours(c));
}

const kindOf = (c: CellModel | undefined): string => (c === undefined || !isFilled(c) ? "none" : c.formula === null ? c.input.kind : (c.cached?.kind ?? "number"));
/** Whether a row holds what the formula would read there, as the row of a like one does: a number is typed for a row that lacks it. */
function feeds(model: WorkbookModel, sheet: SheetModel, { cell }: Formula, row: number): boolean {
  return (cell.formula?.refs ?? []).every((ref) => {
    if ((ref.kind !== "cell" && ref.kind !== "range") || ref.range.top !== cell.at.row || ref.range.bottom !== cell.at.row) return true;
    const on = ref.sheet === null ? sheet : model.sheets.find((s) => s.key === ref.sheet);
    for (let col = ref.range.left; col <= Math.min(ref.range.right, on?.used?.right ?? 0); col++) if (kindOf(on?.cells.get(row, col)) !== kindOf(on?.cells.get(cell.at.row, col))) return false;
    return true;
  });
}

/** Whether a cell shows the total of another sheet in a row whose name no other row there has: "All boats" under five of them. */
function showsTotal(model: WorkbookModel, sheet: SheetModel, cell: CellModel): boolean {
  const name = wordsBeside(sheet, cell.at).toLowerCase();
  return name !== "" && (cell.formula?.refs ?? []).every((ref) => {
    const on = ref.kind === "cell" && ref.sheet !== null ? model.sheets.find((s) => s.key === ref.sheet) : undefined;
    if (ref.kind !== "cell" || on === undefined || on === sheet || !isTotal(on, ref.range.top)) return false;
    return !on.cells.rowNumbers().some((r) => r !== ref.range.top && on.cells.row(r).some(({ input }) => input.kind === "text" && input.s.trim().toLowerCase() === name));
  });
}

/** Whether a formula reads the cells it read before, in the rows where they stand now: rows put to the sheet it reads take it along. */
type Follows = (now: Formula, had: Formula) => boolean;

function oddOn(model: WorkbookModel, sheet: SheetModel, old: SheetModel | undefined, follows: Follows): Odd[] {
  const was = old === undefined ? null : oldOf(old, sheet);
  const rows = old === undefined ? null : rowsNow(old, sheet);
  const moved = rows?.moved === true;
  /** What stood in the cell by its number, where no old cell is known for it: not of a row that stands elsewhere now. */
  const stoodAt = ({ at }: CellModel): CellModel | undefined => ((rows?.now.get(at.row) ?? at.row) === at.row ? old?.cells.get(at.row, at.col) : undefined);
  const block = blocksOf(sheet);
  const cells = sheet.cells.rowNumbers().flatMap((r) => sheet.cells.row(r).filter(isFilled));
  const odd = [...Map.groupBy(cells, (c) => `${c.at.col} ${block(c.at.row)[0]}`).values()].flatMap((column): Odd[] => {
    const all = column.flatMap((c) => formulaOf(c) ?? []);
    const hadThere = (c: CellModel): Formula | null => formulaOf(was?.(c) ?? stoodAt(c));
    const kept = new Set(all.filter((f) => hadThere(f.cell)?.form === f.form).map((f) => f.form));
    const [most = []] = [...Map.groupBy(all, (f) => f.form)].toSorted(([x, a], [y, b]) => Number(kept.has(y)) - Number(kept.has(x)) || b.length - a.length).map(([, fs]) => fs);
    const [like] = most;
    if (like === undefined) return [];
    const [first, last] = [like.cell.at.row, most.at(-1)?.cell.at.row ?? 0];
    const right = new Set(most.map((f) => f.cell.at.row));
    const sure = most.length >= FEW && rowsOf(like.form).length > 0 && rowsOf(like.form).every((n) => n === 0);
    /** What the column held before: a row that was put elsewhere brings what it had with it. */
    const inOld = new Set(old?.cells.rowNumbers().flatMap((r) => holds(old.cells.get(r, hadThere(like.cell)?.cell.at.col ?? like.cell.at.col)) ?? []));
    /** Whether the column has typed numbers among its formulas that nobody put in now: which rows reckon is a person's choice there. */
    const typedBefore = column.some((c) => c.at.row > first && c.at.row < last && formulaOf(c) === null && c.input.kind === "number" && was?.(c) !== undefined);
    /** How the cell of a row put to these reckons with another row than its own, or does not reckon; null where it does as they do. */
    const putOff = (cell: CellModel, now: Formula | null): Pick<Odd, "kind" | "by"> | null => {
      const before = was?.(cell);
      const had = formulaOf(before);
      if (!sure || (had !== null && had.form !== like.form) || inOld.has(holds(cell) ?? "") || isMarked(model, sheet, cell, most) || !feeds(model, sheet, like, cell.at.row)) return null;
      if (now === null) return kept.has(like.form) && before === undefined && cell.input.kind === "number" && !typedBefore ? { kind: "typed", by: 0 } : null;
      const by = showsTotal(model, sheet, cell) ? null : offBy(now.form, like.form);
      return by !== null ? { kind: "row", by } : partlyOff(now.form, like.form) ? { kind: "cells", by: 0 } : null;
    };
    return column.flatMap((cell): Odd[] => {
      const { row } = cell.at;
      const [now, before] = [formulaOf(cell), was?.(cell) ?? stoodAt(cell)];
      const had = formulaOf(before);
      if (right.has(row) && had === null) return [];
      if (now !== null && had !== null) {
        // Rows that moved under a formula that stayed as it was are said by themselves (book-shifted.ts).
        const by = had.stored === now.stored ? null : offBy(now.form, had.form);
        const stood = by === null || !moved ? undefined : old?.cells.get(row + by, before?.at.col ?? 0)?.formula?.stored;
        if (by !== null && follows(now, had)) return [];
        if (by !== null && stood !== now.stored) return [{ cell, kind: "row", by, like: had, count: null }];
      }
      const put = putOff(cell, now);
      if (put !== null) return [{ cell, like, count: most.length, ...put }];
      if (right.has(row) || most.length < LIKE || row < first || row > last || rowsOf(like.form).length === 0) return [];
      const same = before !== undefined && (now === null ? JSON.stringify(before.input) === JSON.stringify(cell.input) : had?.stored === now.stored);
      if (same || isMarked(model, sheet, cell, most)) return [];
      const alone = right.has(row - 1) && right.has(row + 1);
      if (now === null) return alone && had === null && cell.input.kind === "number" && rowsOf(like.form).includes(0) ? [{ cell, kind: "typed", by: 0, like, count: most.length }] : [];
      // One that does as the cell beside it does is right along its row, as the total of a column of totals is.
      if ([-1, 1].some((to) => formulaOf(sheet.cells.get(row, cell.at.col + to))?.form === now.form)) return [];
      const by = offBy(now.form, like.form);
      if (by !== null && (alone || rowsOf(like.form).every((n) => n === 0))) return [{ cell, kind: "row", by, like, count: most.length }];
      return alone && doing(now.form) === doing(like.form) ? [{ cell, kind: "cells", by: 0, like, count: most.length }] : [];
    });
  });
  const byHand = new Set(odd.filter((o) => o.kind === "typed" && !feeds(model, sheet, o.like, o.cell.at.row)).map((o) => o.cell.at.row));
  return odd.filter((o) => o.kind !== "typed" || !byHand.has(o.cell.at.row));
}

const rowSaid = (by: number, one: boolean): string => {
  const [n, own] = [Math.abs(by), one ? "its own" : "their own"];
  return n === 1 ? `the row ${by < 0 ? "above" : "under"} ${own}` : `${n} rows ${by < 0 ? "above" : "under"} ${own}`;
};
const a1 = ({ at }: CellModel): string => formatA1({ top: at.row, bottom: at.row, left: at.col, right: at.col }, null);

function finding(sheet: SheetModel, odd: readonly Odd[]): Finding[] {
  const [first] = odd;
  if (first === undefined) return [];
  const { cell, kind, by, like, count } = first;
  const one = odd.length === 1;
  const at = { row: cell.at.row, col: cell.at.col };
  const own = kind === "row" ? translateFormula(cell.formula?.stored ?? "", { row: at.row + by, col: at.col }, at) : translateFormula(like.stored, like.cell.at, at);
  const right = `\`=${shownFormula(own?.text ?? "")}\``;
  const is = `${one ? "" : `${a1(cell)} `}\`=${shownFormula(cell.formula?.stored ?? "")}\``;
  const others = `the ${count ?? 0} others like ${one ? "it" : "them"} in the column`;
  const seen: Readonly<Record<Kind, string>> = {
    row: `${one ? "its formula reads" : "their formulas read"} ${rowSaid(by, one)}, ${is}, where ${count === null ? `${one ? "it" : "they"} read ${one ? "its" : "their"} own before` : `${others} read their own`}`,
    cells: `${one ? "its formula reads" : "their formulas read"} other cells, ${is}, than ${others}`,
    typed: `${one ? "a typed number stands" : "typed numbers stand"} among ${count ?? 0} formulas like ${right}: ${one ? "it stays as it is" : "they stay as they are"} when the figures behind ${one ? "it" : "them"} change`,
  };
  return [{
    key: `odd ${kind} ${sheet.name} ${a1(cell)}`,
    at: cellsOn(sheet.name, odd.map((o) => o.cell.at)),
    seen: seen[kind],
    fix: kind === "typed" ? `Have ${one ? "a formula reckon it" : "formulas reckon them"}, ${one ? "" : `${a1(cell)} `}${right}, or say in your reply why ${one ? "it is a number" : "they are numbers"}` : `Make ${one ? "it" : a1(cell)} ${right}${one ? "" : " and the others likewise"}, or say in your reply why ${one ? "it reads" : "they read"} those`,
    rank: 1,
    ...(kind === "typed" ? { typed: odd.flatMap((o) => (o.cell.input.kind === "number" ? [o.cell.input.n] : [])) } : {}),
  }];
}

/** The cells that differ from their column since the change; all of them where no old file is known. */
export function oddFormulas({ was, now }: BookLook): Finding[] {
  const old = new Map(was === null ? [] : [...sheetsNow(was.model, now.model)].map(([a, b]) => [b, a] as const));
  const sheetOf = (model: WorkbookModel | undefined, on: CellModel, key: SheetModel["key"] | null): SheetModel | undefined => model?.sheets.find((s) => s.key === (key ?? on.at.sheet));
  const follows: Follows = (is, had) => {
    const [refs, before] = [is.cell.formula?.refs ?? [], had.cell.formula?.refs ?? []];
    return (
      refs.length === before.length &&
      refs.every((ref, n) => {
        const from = before[n];
        if ((ref.kind !== "cell" && ref.kind !== "range") || from === undefined || from.kind !== ref.kind) return false;
        const [to, own] = [sheetOf(now.model, is.cell, ref.sheet), sheetOf(was?.model, had.cell, from.sheet)];
        if (to === undefined || own === undefined || old.get(to) !== own) return false;
        const rows = rowsNow(own, to).now;
        return ref.range.left === from.range.left && rows.get(from.range.top) === ref.range.top && rows.get(from.range.bottom) === ref.range.bottom;
      })
    );
  };
  return now.model.sheets.flatMap((sheet) => {
    if (sheet.kind !== "worksheet") return [];
    return [...Map.groupBy(oddOn(now.model, sheet, old.get(sheet), follows), (o) => `${o.kind} ${o.by} ${o.count === null}`).values()].flatMap((odd) => finding(sheet, odd));
  });
}
