// set_cells: each item's cells planned against the draft, refused or written by its column's rules. A typed value
// in a formula column needs departure: true; text in a number column must be a number or sent as {text}; a number
// into a codes column is refused with both readings; a formula is checked.
import type { CellInput, RefusalReason } from "@agentic-office/contracts";
import {
  columnLetters,
  type CellAt,
  type OpId,
  type RangeAt,
  type SetCells,
  type ValueInput,
} from "@agentic-office/types";
import { shownFormula } from "../formula/index.ts";
import { isTextHeading, kindOf, textOf } from "../regions/grid.ts";
import type { CellModel, SheetModel } from "../sml/index.ts";
import type { CellContent } from "../sheet-write/index.ts";
import { dateXf, typedXf, writtenXf } from "./classes.ts";
import {
  a1,
  addressAt,
  columnAt,
  refuse,
  writableSheet,
  type CellWrite,
  type Column,
  type PlanContext,
  type Planned,
} from "./context.ts";
import { cellMatches, expectAt, isEmpty, type Scalar } from "./expect.ts";
import { checkFormula } from "./formula.ts";
import { withTableNotes } from "./table-refs.ts";
import { againstMerges, blank, figureInTotals, headedBy, readOnlyCell } from "./guards.ts";
import { headingText } from "./headings.ts";
import { undoing } from "./merges.ts";
import { mismatch } from "./mismatch.ts";
import { noteTyped } from "./patterned.ts";
import { noteValidation } from "./validated.ts";
import { numberFromText, readValue, type SentValue } from "./values.ts";

type Item = SetCells["items"][number];
type CorrectedCall = Extract<RefusalReason, { code: "formula_column" }>["options"][number];

const invalid = (path: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path, problem, expected, didYouMean: null }],
});

/** A refusal of a value of item `k`, with the item's place in the call before its path, so the item is named. */
const inItem = (r: RefusalReason, k: number): RefusalReason =>
  r.code === "invalid_input"
    ? { ...r, issues: r.issues.map((i) => ({ ...i, path: `cells[${k}].${i.path}` })) }
    : r;

function columnName(col: Column, at: CellAt): string {
  const header = col.profile?.header ?? null;
  return header === null ? columnLetters(at.col) : `${columnLetters(at.col)} "${header}"`;
}

function setCall(
  ctx: PlanContext,
  sheet: SheetModel,
  cell: Record<string, unknown>,
): CorrectedCall {
  return { tool: "sheet.set", input: { base: ctx.base, sheet: sheet.name, cells: [cell] } };
}

/** formula_column, with the fill that keeps the column's formula and the set that departs from it. */
function formulaColumn(
  ctx: PlanContext,
  sheet: SheetModel,
  at: CellAt,
  col: Column,
  sent: ValueInput,
  expect: Scalar | undefined,
): RefusalReason {
  const g = col.profile?.group;
  const like =
    g === undefined || g === null
      ? null
      : at.row > g.first.row
        ? { ...at, row: at.row - 1 }
        : g.last;
  const fill: CorrectedCall = {
    tool: "sheet.fill",
    input: {
      base: ctx.base,
      sheet: sheet.name,
      fills: [{ range: a1(at), like: like === null ? a1(at) : a1(like) }],
    },
  };
  const set = setCall(ctx, sheet, {
    at: a1(at),
    ...(expect === undefined ? {} : { expect }),
    value: sent,
    departure: true,
  });
  return {
    code: "formula_column",
    at: addressAt(ctx.model, at),
    column: columnName(col, at),
    formula: g?.firstFormula ?? "",
    options: [fill, set],
  };
}

/** The width of the column's codes: the most common length of its digit texts. */
function codeWidth(sheet: SheetModel, col: Column, at: CellAt): number {
  const lengths = new Map<number, number>();
  const r = col.region;
  if (r === undefined) return 0;
  for (let row = r.data.first; row <= r.data.last; row++) {
    const c = sheet.cells.get(row, at.col);
    if (c?.input.kind === "text" && /^\d+$/u.test(c.input.s))
      lengths.set(c.input.s.length, (lengths.get(c.input.s.length) ?? 0) + 1);
  }
  return [...lengths].sort((a, b) => b[1] - a[1])[0]?.[0] ?? 0;
}

/** The header row's cell of the column, a merge's top-left cell where a merge covers it. */
function headerCell(sheet: SheetModel, row: number, col: number): CellModel | undefined {
  const m = sheet.merges.find((x) => row >= x.top && row <= x.bottom && col >= x.left && col <= x.right);
  return m === undefined ? sheet.cells.get(row, col) : sheet.cells.get(m.top, m.left);
}

/**
 * A column of numbers alone under a word: no data cell holds a word, and its header is a word, not a number or a date
 * taken for one. Only such a column refuses a word; a column of mixed kinds takes one, as Excel does.
 */
function numbersOnly(ctx: PlanContext, sheet: SheetModel, col: number, region: Column["region"]): boolean {
  if (region === undefined || region.headerRow === null) return false;
  const head = headerCell(sheet, region.headerRow, col);
  if (head === undefined || !isTextHeading(head, ctx.model.styles)) return false;
  for (let row = region.data.first; row <= region.data.last; row++) {
    const c = sheet.cells.get(row, col);
    if (c !== undefined && textOf(c) !== null && kindOf(c, ctx.model.styles) === "text") return false;
  }
  return true;
}

/** The value after the column's type rules: number_from_text, or type_mismatch. */
function typed(
  ctx: PlanContext,
  sheet: SheetModel,
  at: CellAt,
  col: Column,
  v: SentValue,
  expect: Scalar | undefined,
): SentValue | RefusalReason {
  const p = col.profile;
  if (!ctx.classes || !col.data || p === undefined) return v;
  const base = { at: addressAt(ctx.model, at), column: columnName(col, at) };
  const keep = expect === undefined ? {} : { expect };
  if (p.codes && v.kind === "number") {
    const digits = String(Math.trunc(Math.abs(v.n)));
    const padded = digits.padStart(codeWidth(sheet, col, at), "0");
    const readings = [...new Set([padded, digits])].map((text) =>
      setCall(ctx, sheet, { at: a1(at), ...keep, value: { text } }),
    );
    return {
      code: "type_mismatch",
      ...base,
      columnType: "codes",
      sent: String(v.n),
      options: readings,
    };
  }
  if (p.type !== "number" || p.codes || v.kind !== "text" || v.explicit) return v;
  const n = numberFromText(v.s);
  if (n !== null) {
    ctx.notes.push({ note: "number_from_text", at: addressAt(ctx.model, at), from: v.s, to: n });
    return { kind: "number", n };
  }
  if (!numbersOnly(ctx, sheet, at.col, col.region)) return v;
  const options = [setCall(ctx, sheet, { at: a1(at), ...keep, value: { text: v.s } })];
  return {
    code: "type_mismatch",
    ...base,
    columnType: "number",
    sent: JSON.stringify(v.s),
    options,
  };
}

/** The column's own formula is what the cell holds. */
function holdsGroup(c: CellModel | undefined, col: Column): boolean {
  const g = col.profile?.group;
  return c?.formula != null && g != null && c.formula.relative === g.relative;
}

/** The longest text a cell holds in Excel, which opens no file with a longer one. */
const MOST_TEXT = 32_767;

interface Content {
  readonly content: CellContent;
  readonly input: CellInput;
}

function contentOf(ctx: PlanContext, at: CellAt, v: SentValue): Content | RefusalReason {
  switch (v.kind) {
    case "empty":
      return { content: v, input: v };
    case "number":
      return { content: v, input: v };
    case "date":
      return { content: { kind: "number", n: v.n }, input: { kind: "number", n: v.n } };
    case "bool":
      return { content: v, input: v };
    case "text":
      if (v.s.length > MOST_TEXT)
        return invalid(
          "text",
          `the text has ${v.s.length.toLocaleString("en-US")} characters, and a cell takes 32,767`,
          "write it in parts, each in a cell of its own",
        );
      return { content: { kind: "text", s: v.s }, input: { kind: "text", s: v.s } };
    case "formula": {
      const f = checkFormula(v.text, at, ctx.model, addressAt(ctx.model, at), ctx.tablesComing, undefined, ctx.writesSpills === true);
      if (!f.ok) return f.reason;
      withTableNotes(ctx.notes, f.notes);
      return {
        content: { kind: "formula", stored: f.stored, array: f.array, ...(f.spills === false ? {} : { spills: f.spills }) },
        input: { kind: "formula", text: `=${shownFormula(f.stored)}` },
      };
    }
  }
}

/** expect is missing where the cell holds something, or does not match it. */
function expectFails(
  ctx: PlanContext,
  c: CellModel | undefined,
  item: Item,
  expect: Scalar | undefined,
  col: Column,
): boolean {
  if (item.expect === undefined) return !ctx.expectOptional && !isEmpty(c);
  return (
    expect === undefined ||
    !cellMatches(c, expect, { model: ctx.model, group: col.profile?.group ?? null })
  );
}

/** One cell of a set item, planned. */
function planCell(
  ctx: PlanContext,
  sheet: SheetModel,
  op: OpId,
  item: Item,
  range: Item["at"],
  at: CellAt,
  sent: ValueInput,
): CellWrite | RefusalReason {
  const locked = readOnlyCell(ctx, sheet, at, true);
  if (locked !== null) return locked;
  const c = sheet.cells.get(at.row, at.col);
  const col = columnAt(ctx.model, sheet, at);
  const expect = expectAt(item.expect, range, at);
  if (expectFails(ctx, c, item, expect, col))
    return mismatch(ctx, sheet, at, item.expect ?? null, col);
  const read = readValue(sent, ctx.model.date1904);
  if (!read.ok)
    return invalid("value", read.problem, "a number, text, true, false, null, {text}, {date} or {number, format}");
  const isFormula = read.value.kind === "formula";
  // A column of per-row formulas or a spill has no one formula to restore; the cell guards still hold.
  const table = headedBy(sheet, at);
  if (table !== undefined) {
    const heading = headingText(ctx, table, at, sent);
    if ("code" in heading) return heading;
    return { op, at, content: heading, input: heading, xf: writtenXf(ctx, sheet, at, col), how: "written" };
  }
  const formulaCol =
    ctx.classes && col.data && col.profile?.role === "formula" && col.profile.group !== null;
  if (formulaCol && !isFormula && item.departure !== true && (isEmpty(c) || holdsGroup(c, col)))
    return formulaColumn(ctx, sheet, at, col, sent, expect);
  const v = typed(ctx, sheet, at, col, read.value, expect);
  if ("code" in v) return v;
  const figure = v.kind === "number" || v.kind === "bool" || v.kind === "date" ? figureInTotals(ctx, sheet, at) : null;
  if (figure !== null) return figure;
  const made = contentOf(ctx, at, v);
  if ("code" in made) return made;
  noteValidation(ctx, sheet, at, v);
  noteTyped(ctx, sheet, at, v);
  let xf = writtenXf(ctx, sheet, at, col);
  if (v.kind === "date") xf = dateXf(ctx, xf, v.time);
  if (v.kind === "number" && v.format !== undefined) xf = typedXf(ctx, at, xf, v.format);
  return { op, at, content: made.content, input: made.input, xf, how: "written" };
}

function valueAt(item: Item, range: Item["at"], at: CellAt): ValueInput | undefined {
  if (item.values === undefined) return item.value;
  return item.values[at.row - range.top]?.[at.col - range.left];
}

function shapeProblem(item: Item, range: Item["at"]): string | null {
  if ((item.value === undefined) === (item.values === undefined))
    return "send exactly one of value and values";
  const v = item.values;
  if (v === undefined) return null;
  const width = range.right - range.left + 1;
  return v.length !== range.bottom - range.top + 1 || v.some((r) => r.length !== width)
    ? "values must hold one array per row of the range, each as wide as the range"
    : null;
}

/** Item `k` planned: its cells' writes, the merges it undoes put in `undone`, or its refusal. */
function planItem(
  ctx: PlanContext,
  item: Item,
  k: number,
  id: OpId,
  undone: Set<RangeAt>,
): CellWrite[] | RefusalReason {
  const sheet = writableSheet(ctx.model, item.at.sheet, item.at);
  if ("code" in sheet) return sheet;
  const shape = shapeProblem(item, item.at);
  if (shape !== null)
    return invalid(`cells[${k}]`, shape, "value for one cell or for every cell, or values");
  const merged = againstMerges(ctx, sheet, item.at, item.split);
  if (!merged.ok) return merged.reason;
  for (const m of merged.undone) undone.add(m);
  const writes: CellWrite[] = [];
  for (let row = merged.range.top; row <= merged.range.bottom; row++)
    for (let col = merged.range.left; col <= merged.range.right; col++) {
      const at = { sheet: item.at.sheet, row, col };
      const sent = valueAt(
        item,
        item.at,
        merged.range === item.at ? at : { ...at, row: item.at.top, col: item.at.left },
      );
      if (merged.skip(at)) {
        if (!blank(sent)) return innerMerge(ctx, sheet, at);
        continue;
      }
      const w = planCell(ctx, sheet, id, item, merged.range, at, sent ?? null);
      // The cell sent was read as empty, or as what it holds unseen, where the merge shows its first cell's value.
      const unread = "code" in w && w.code === "expected_value_mismatch" && merged.range !== item.at;
      if (unread) return innerMerge(ctx, sheet, { ...at, row: item.at.top, col: item.at.left });
      if ("code" in w) return inItem(w, k);
      writes.push(w);
    }
  return writes;
}

export function planSet(ctx: PlanContext, op: SetCells, id: OpId): Planned {
  const writes: CellWrite[] = [];
  const undone = new Set<RangeAt>();
  const refused: RefusalReason[] = [];
  for (const [k, item] of op.items.entries()) {
    const one = planItem(ctx, item, k, id, undone);
    if (Array.isArray(one)) for (const w of one) writes.push(w);
    // A table the batch makes has the headers it types: one refused may be the column a further formula lacks.
    else if (refused.length === 0 || one.code !== "column_not_found") refused.push(one);
    if (refused.length > 0 && ctx.everyRefusal !== true) break;
  }
  const [first, ...also] = refused;
  return first === undefined ? { ok: true, writes, rules: undoing(undone) } : refuse(first, also);
}

function innerMerge(ctx: PlanContext, sheet: SheetModel, at: CellAt): RefusalReason {
  const m = sheet.merges.find(
    (x) => at.row >= x.top && at.row <= x.bottom && at.col >= x.left && at.col <= x.right,
  );
  const top = m === undefined ? at : { ...at, row: m.top, col: m.left };
  return {
    code: "in_merged_cell",
    range: addressAt(ctx.model, at),
    merge:
      m === undefined
        ? addressAt(ctx.model, at)
        : `${a1(top)}:${a1({ ...at, row: m.bottom, col: m.right })}`,
    topLeft: a1(top),
  };
}
