// fill: one formula, sent or copied from a cell (like), written into each cell of a row or a column, translated to it
// as Excel's fill does. Each target must be empty, already the formula, or a departure the view flagged; any other
// content only when overwrites lists it. One plain formula per cell: no new shared group. The conditional formats and
// validations over what the fill copies grow with it (fill-rules.ts).
import type { RefusalReason, ShownCell } from "@agentic-office/contracts";
import type { CellAt, FillFormula, OpId, RangeAt, XfIndex } from "@agentic-office/types";
import { shownFormula, translateFormula } from "../formula/index.ts";
import type { CellModel, SheetModel } from "../sml/index.ts";
import { writtenXf } from "./classes.ts";
import {
  addressAt,
  cellsOf,
  columnAt,
  refuse,
  sheetOf,
  shownAt,
  writableSheet,
  type CellWrite,
  type PlanContext,
  type Planned,
} from "./context.ts";
import { cellMatches, isEmpty, type Scalar } from "./expect.ts";
import { checkFormula } from "./formula.ts";
import { withTableNotes } from "./table-refs.ts";
import { againstMerges, readOnlyCell } from "./guards.ts";
import { undoing } from "./merges.ts";
import { mismatch } from "./mismatch.ts";
import { rulesFollowing, type RuleGrowth } from "./fill-rules.ts";

type Fill = FillFormula["fills"][number];

const invalid = (path: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path, problem, expected, didYouMean: null }],
});

interface Source {
  readonly stored: string;
  readonly from: CellAt;
  /** like: the named cell's exact xf. */
  readonly xf: XfIndex | null;
}

function sourceOf(ctx: PlanContext, f: Fill, k: number): Source | RefusalReason {
  if ((f.formula === undefined) === (f.like === undefined))
    return invalid(
      `fills[${k}]`,
      "send exactly one of formula and like",
      "formula, or like naming one formula cell",
    );
  const first = { sheet: f.range.sheet, row: f.range.top, col: f.range.left };
  if (f.formula !== undefined) {
    const text = f.formula.startsWith("=") ? f.formula : `=${f.formula}`;
    const address = addressAt(ctx.model, first);
    const checked = checkFormula(text, first, ctx.model, address, ctx.tablesComing, f.range.bottom);
    if (!checked.ok) return checked.reason;
    withTableNotes(ctx.notes, checked.notes);
    return { stored: checked.stored, from: first, xf: null };
  }
  const like = f.like as CellAt;
  const c = sheetOf(ctx.model, like.sheet)?.cells.get(like.row, like.col);
  if (c?.formula == null || c.formula.storage === "data_table")
    return invalid(
      `fills[${k}].like`,
      `${addressAt(ctx.model, like)} holds no formula`,
      "like naming one formula cell",
    );
  const checked = checkFormula(
    `=${shownFormula(c.formula.stored)}`,
    like,
    ctx.model,
    addressAt(ctx.model, like),
  );
  if (!checked.ok) return checked.reason;
  return { stored: c.formula.stored, from: like, xf: c.xf };
}

/** The first cell's expect, when the range's first cell holds something. */
function expectFails(ctx: PlanContext, sheet: SheetModel, f: Fill, at: CellAt): boolean {
  const c = sheet.cells.get(at.row, at.col);
  if (f.expect === undefined) return !ctx.expectOptional && !isEmpty(c);
  const e = Array.isArray(f.expect) ? f.expect[0]?.[0] : f.expect;
  const col = columnAt(ctx.model, sheet, at);
  return (
    e === undefined ||
    !cellMatches(c, e as Scalar, { model: ctx.model, group: col.profile?.group ?? null })
  );
}

/**
 * Whether the cell may be filled without overwrites: empty, already this formula, a flagged departure, or a cell of
 * the formula the call's expect named, which the fill replaces (`replacing`: its relative form).
 */
function mayFill(
  ctx: PlanContext,
  sheet: SheetModel,
  at: CellAt,
  input: string,
  replacing: string | null,
): boolean {
  const c = sheet.cells.get(at.row, at.col);
  if (isEmpty(c) || (c?.input.kind === "formula" && c.input.text === input)) return true;
  if (replacing !== null && c?.formula?.relative === replacing) return true;
  const col = columnAt(ctx.model, sheet, at);
  return col.profile?.departures.some((d) => d.at.row === at.row && d.at.col === at.col) === true;
}

function planOne(
  ctx: PlanContext,
  f: Fill,
  k: number,
  id: OpId,
  undone: Set<RangeAt>,
): CellWrite[] | RefusalReason {
  const sheet = writableSheet(ctx.model, f.range.sheet);
  if ("code" in sheet) return sheet;
  const r = f.range;
  if (r.top !== r.bottom && r.left !== r.right)
    return invalid(
      `fills[${k}].range`,
      "a fill runs along one row or one column",
      "a range one row high or one column wide",
    );
  const source = sourceOf(ctx, f, k);
  if ("code" in source) return source;
  const merged = againstMerges(ctx, sheet, r, f.split);
  if (!merged.ok) return merged.reason;
  for (const m of merged.undone) undone.add(m);
  const cells = cellsOf(merged.range).filter((at) => !merged.skip(at));
  for (const at of cells) {
    const locked = readOnlyCell(ctx, sheet, at);
    if (locked !== null) return locked;
  }
  const first = cells[0] ?? { sheet: r.sheet, row: r.top, col: r.left };
  const guard = firstCell(ctx, sheet, f, source, first, id);
  if ("code" in guard) return guard;
  return writesOf(ctx, sheet, { f, source, id, replacing: guard.replacing }, cells);
}

/**
 * The first cell's guard: one that already holds the formula the fill writes there, its own `like` among them, is not
 * overwritten; else its expect must hold. The formula an expect named, in relative form, is what the fill replaces.
 */
function firstCell(
  ctx: PlanContext,
  sheet: SheetModel,
  f: Fill,
  source: Source,
  first: CellAt,
  id: OpId,
): { readonly replacing: string | null } | RefusalReason {
  const own = fillCell(ctx, sheet, source, first, id);
  const kept = !("code" in own) && sameInput(sheet.cells.get(first.row, first.col), own);
  if (!kept && expectFails(ctx, sheet, f, first))
    return mismatch(ctx, sheet, first, f.expect ?? null, columnAt(ctx.model, sheet, first));
  const replacing =
    f.expect === undefined
      ? null
      : (sheet.cells.get(first.row, first.col)?.formula?.relative ?? null);
  return { replacing };
}

/** Each cell's write; the cells it would overwrite unasked, refused together. */
function writesOf(
  ctx: PlanContext,
  sheet: SheetModel,
  fill: { f: Fill; source: Source; id: OpId; replacing: string | null },
  cells: readonly CellAt[],
): CellWrite[] | RefusalReason {
  const listed = new Set((fill.f.overwrites ?? []).map((c) => `${c.row},${c.col}`));
  const blocked: ShownCell[] = [];
  const out: CellWrite[] = [];
  for (const at of cells) {
    const w = fillCell(ctx, sheet, fill.source, at, fill.id);
    if ("code" in w) return w;
    const input = w.input?.kind === "formula" ? w.input.text : "";
    if (!mayFill(ctx, sheet, at, input, fill.replacing) && !listed.has(`${at.row},${at.col}`))
      blocked.push(shownAt(ctx.model, sheet, at));
    out.push(w);
  }
  return blocked.length > 0 ? { code: "fill_would_overwrite", cells: blocked } : out;
}

const sameInput = (c: CellModel | undefined, w: CellWrite): boolean =>
  c !== undefined && w.input !== undefined && JSON.stringify(c.input) === JSON.stringify(w.input);

/** The source's formula translated to one target cell, with the xf it takes. */
function fillCell(
  ctx: PlanContext,
  sheet: SheetModel,
  source: Source,
  at: CellAt,
  id: OpId,
): CellWrite | RefusalReason {
  const t = translateFormula(source.stored, source.from, at);
  if (t === null || t.offGrid > 0)
    return {
      code: "formula_invalid",
      at: addressAt(ctx.model, at),
      formula: `=${shownFormula(source.stored)}`,
      position: 1,
      problem: "a reference moves off the sheet",
    };
  const xf = source.xf ?? writtenXf(ctx, sheet, at, columnAt(ctx.model, sheet, at));
  return {
    op: id,
    at,
    content: { kind: "formula", stored: t.text },
    input: { kind: "formula", text: `=${shownFormula(t.text)}` },
    xf,
    how: "filled",
  };
}

/** The rule growths with `more` in: a later growth of a rule replaces the earlier one. */
function grown(rules: RuleGrowth[], more: readonly RuleGrowth[]): void {
  for (const g of more) {
    const i = rules.findIndex((x) => x.kind === g.kind && x.from === g.from);
    if (i >= 0) rules[i] = g;
    else rules.push(g);
  }
}

/** Every fill planned; the cells each would overwrite unasked are refused together, so one resend names them all. */
export function planFill(ctx: PlanContext, op: FillFormula, id: OpId): Planned {
  const writes: CellWrite[] = [];
  const blocked: ShownCell[] = [];
  const rules: RuleGrowth[] = [];
  const undone = new Set<RangeAt>();
  for (const [k, f] of op.fills.entries()) {
    const one = planOne(ctx, f, k, id, undone);
    if (!Array.isArray(one) && one.code === "fill_would_overwrite") blocked.push(...one.cells);
    else if (!Array.isArray(one)) return refuse(one);
    else writes.push(...one);
    const sheet = sheetOf(ctx.model, f.range.sheet);
    if (sheet !== undefined) grown(rules, rulesFollowing(sheet, f.range, f.like ?? null, rules));
  }
  return blocked.length > 0
    ? refuse({ code: "fill_would_overwrite", cells: blocked })
    : { ok: true, writes, rules: [...rules, ...undoing(undone)] };
}
