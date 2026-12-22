// Departures: the cells of a column that differ from it. In a formula column, each break of its group: a typed
// value, another formula, or an empty cell. In any column, an error value, text among numbers, and a class that most
// of the column does not carry; and a total that covers only part of the data rows. Section rows are no departure,
// and neither is a mark for a suppressed value among numbers, nor blank text, which a formula such as
// =IF(C5=0,"",E5/C5) shows as an empty cell.
import type { Departure } from "@agentic-office/contracts";
import type { CellModel, ColumnProfile } from "../sml/model.ts";
import { filledRows, isFilled, valueOf } from "./grid.ts";
import { typingKind } from "./grid-rows.ts";
import type { ProfileContext } from "./profile.ts";

/** Inferred: a class departs only from a column whose dominant class holds this share of its cells. */
const STYLE_SHARE = 0.8;

function breaks(ctx: ProfileContext, p: Omit<ColumnProfile, "departures">): Departure[] {
  const g = p.group;
  if (p.role !== "formula" || g === null) return [];
  return g.breaks.flatMap((at): Departure[] => {
    const c = ctx.sheet.cells.get(at.row, at.col);
    if (!isFilled(c)) return [{ kind: "empty_in_formula_column", at }];
    if (c.input.kind === "formula") return [{ kind: "formula_differs", at, formula: c.input.text }];
    const value = valueOf(c);
    return value === null ? [] : [{ kind: "typed_in_formula_column", at, value }];
  });
}

function styleDepartures(
  ctx: ProfileContext,
  p: Omit<ColumnProfile, "departures">,
  cells: readonly CellModel[],
): Departure[] {
  const classOf = (c: CellModel) => ctx.styles.classOf(c.xf)?.id;
  const same = cells.filter((c) => classOf(c) === p.style).length;
  if (cells.length < 2 || same < STYLE_SHARE * cells.length) return [];
  return cells.flatMap((c): Departure[] => {
    const style = classOf(c);
    return style === undefined || style === p.style || ctx.sections.has(c.at.row)
      ? []
      : [{ kind: "style_differs", at: c.at, style }];
  });
}

function valueDepartures(
  ctx: ProfileContext,
  p: Omit<ColumnProfile, "departures">,
  cells: readonly CellModel[],
): Departure[] {
  return cells.flatMap((c): Departure[] => {
    const v = valueOf(c);
    if (v?.kind === "error") return [{ kind: "error_value", at: c.at, error: v.e }];
    if (
      p.type !== "number" ||
      v?.kind !== "text" ||
      v.s.trim() === "" ||
      typingKind(c, ctx.styles) === "missing"
    )
      return [];
    return [{ kind: "text_in_number_column", at: c.at, text: v.s }];
  });
}

function partialTotal(ctx: ProfileContext, p: Omit<ColumnProfile, "departures">): Departure[] {
  const t = p.total;
  if (t === null || t.covers !== "partial") return [];
  const c = ctx.sheet.cells.get(t.at.row, t.at.col);
  const sheet = ctx.sheet.key;
  const ref = c?.formula?.refs.find(
    (r) =>
      r.kind === "range" &&
      r.range.left === p.col &&
      r.range.right === p.col &&
      (r.sheet === null || r.sheet === sheet),
  );
  if (ref === undefined || ref.kind !== "range") return [];
  const rows = filledRows(ctx.sheet, p.col, ctx.shape.data);
  const [first, last] = [rows[0] ?? ref.range.top, rows.at(-1) ?? ref.range.bottom];
  return [
    {
      kind: "total_partial",
      at: t.at,
      covers: { sheet, ...ref.range },
      dataRows: { sheet, top: first, left: p.col, bottom: last, right: p.col },
    },
  ];
}

/** The column's departures, top to bottom. */
export function columnDepartures(
  ctx: ProfileContext,
  p: Omit<ColumnProfile, "departures">,
  cells: readonly CellModel[],
  _empty: readonly number[],
): Departure[] {
  // In a table whose formulas run across, each row is its own series, so a column's cells need not share a class.
  const all = [
    ...breaks(ctx, p),
    ...valueDepartures(ctx, p, cells),
    ...(ctx.across ? [] : styleDepartures(ctx, p, cells)),
    ...partialTotal(ctx, p),
  ];
  return all.sort((a, b) => a.at.row - b.at.row);
}
