// What of the workbook ends at a list's last row: the tables, names, formulas, rules and charts over exactly
// its rows, which take a row that joins it, the names that end there and start elsewhere, which do not, and the ranges
// that read rows under it on their own.
import type { DefinedName, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { formatA1, type Area, type CellAt } from "@agentic-office/types";
import type { SheetEdit } from "./edits.ts";
import type { List } from "./joins.ts";
import { writtenCells } from "./written-cells.ts";

/** A range of the list's sheet that a formula or a name reads. */
export interface Read {
  readonly area: Area;
  readonly by: string;
  /** The formula's cell; null for a name. */
  readonly at: CellAt | null;
}

export interface Spans {
  /** Something takes a row that joins the list. */
  readonly any: boolean;
  /** The names a person gave that end at its last row: `exact`: over its rows, or its header and them. */
  readonly names: readonly { readonly name: string; readonly area: Area; readonly exact: boolean }[];
  /** The formulas and names that read rows under the list apart from it. */
  readonly under: readonly Read[];
  /** The formula cells over exactly its rows. */
  readonly formulas: readonly CellAt[];
}

const shares = (a: Area, b: Area): boolean => a.left <= b.right && b.left <= a.right;

/** Whether an area is over exactly the list's rows, or its header row right above and them. */
const exactly = (a: Area, l: List): boolean =>
  a.bottom === l.area.bottom &&
  shares(a, l.area) &&
  (a.top === l.area.top || (l.header === l.area.top - 1 && a.top === l.header));

const areasOf = (refs: DefinedName["refs"], own: boolean, s: SheetModel): Area[] =>
  refs.flatMap((r) =>
    (r.kind === "range" || r.kind === "cell") && (r.sheet === s.key || (own && r.sheet === null)) ? [r.range] : [],
  );

/** Every range of `s` a formula or a name of the workbook reads. */
export function readsOn(model: WorkbookModel, s: SheetModel): Read[] {
  const out: Read[] = [];
  for (const host of model.sheets)
    for (const n of host.cells.rowNumbers())
      for (const c of host.cells.row(n)) {
        if (c.formula === null) continue;
        const { row, col } = c.at;
        for (const area of areasOf(c.formula.refs, host.key === s.key, s))
          if (area.top < area.bottom)
            out.push({ area, at: c.at, by: formatA1({ top: row, bottom: row, left: col, right: col }, host.name) });
      }
  for (const n of model.names)
    for (const area of areasOf(n.refs, n.scope === s.key, s))
      if (n.builtin === null && area.top < area.bottom) out.push({ area, at: null, by: `the name ${n.name}` });
  return out;
}

/** The rules and charts over exactly the list's rows, or what the model does not read as ranges (x14). */
const others = (model: WorkbookModel, s: SheetModel, l: List): boolean =>
  s.ext.length > 0 ||
  s.conditional.some((c) => c.at.some((a) => exactly(a, l))) ||
  s.validations.some((v) => v.at.some((a) => exactly(a, l))) ||
  model.kept.some((k) => k.reads.some((a) => a.sheet === s.key && exactly(a.range, l)));

/** `reads`: every range of the list's sheet that is read (readsOn); `asked`: the rows are put into the list by name. */
export function spansOf(model: WorkbookModel, s: SheetModel, list: List, reads: readonly Read[], asked: boolean): Spans {
  const names = model.names.flatMap((n) => areasOf(n.refs, n.scope === s.key, s).map((area) => ({ n, area })));
  const formulas = reads.flatMap((r) => (r.at !== null && exactly(r.area, list) ? [r.at] : []));
  return {
    any:
      list.table !== null ||
      formulas.length > 0 ||
      names.some((x) => exactly(x.area, list)) ||
      (asked && s.autoFilter !== null && exactly(s.autoFilter, list)) ||
      others(model, s, list),
    names: names.flatMap(({ n, area }) =>
      n.builtin !== null || n.hidden || area.bottom !== list.area.bottom || !shares(area, list.area)
        ? []
        : [{ name: n.name, area, exact: exactly(area, list) }],
    ),
    under: reads.filter((r) => r.area.top > list.area.bottom && shares(r.area, list.area)),
    formulas,
  };
}

/** The formula cells the save wrote that read exactly the list's rows, as their lines say. */
export function grownFormulas(
  model: WorkbookModel,
  spans: Spans,
  edits: readonly SheetEdit[],
  named: (sheet: string) => string,
): CellAt[] {
  const wrote = new Map(
    [...new Set(spans.formulas.map((at) => at.sheet))].map((key) => {
      const name = model.sheets.find((s) => s.key === key)?.name;
      const mine = edits.filter((e) => "sheet" in e && named(e.sheet) === name);
      return [key, new Set(writtenCells(mine).map((c) => `${c.row}:${c.col}`))] as const;
    }),
  );
  return spans.formulas.filter((at) => wrote.get(at.sheet)?.has(`${at.row}:${at.col}`) === true);
}
