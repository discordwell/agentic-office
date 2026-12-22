// The cells a save made show an error, for its receipt: one formula that stands in several cells is said once, by its
// first cell, with how many show the same and where, so that the reply can give the number and no cell goes untold.
import type { RecalcFacts } from "@agentic-office/contracts";
import { formatA1, parseA1 } from "@agentic-office/types";
import { relativeForm } from "../../core/formula/index.ts";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { areasOf } from "./areas.ts";

export type NewError = Extract<RecalcFacts, { ran: true }>["newErrors"][number];

interface At {
  readonly error: NewError;
  readonly sheet: SheetModel | undefined;
  readonly row: number;
  readonly col: number;
}

/** Areas named one by one; past this many they are counted. */
const AREAS = 6;

/** Each error of `errors` the saved workbook still shows, those of one formula as one text. */
export function errorsNow(errors: readonly NewError[], after: WorkbookModel): string[] {
  const shown = [...new Map(errors.map((e) => [e.at, e])).values()].flatMap((error): At[] => {
    const p = parseA1(error.at);
    if (!p.ok) return [{ error, sheet: undefined, row: 0, col: 0 }];
    const { top: row, left: col } = p.range;
    const sheet = after.sheets.find((s) => s.name === p.sheet) ?? after.sheets[0];
    return sheet?.cells.get(row, col)?.cached?.kind === "error" ? [{ error, sheet, row, col }] : [];
  });
  const alike = Map.groupBy(shown, ({ error: e, sheet, row, col }) => {
    const form = relativeForm(e.formula.replace(/^=/u, ""), { row, col }) ?? e.formula;
    return `${String(sheet?.key)} ${e.error} ${form}`;
  });
  return [...alike.values()].flatMap((all) => {
    const [first, ...more] = all;
    if (first === undefined) return [];
    const { at, error, formula, cause } = first.error;
    const said = `${at} ${error} ${formula}${cause === null ? "" : ` (${cause})`}`;
    if (more.length === 0) return [said];
    const areas = areasOf(more.toSorted((a, b) => a.row - b.row)).map((a) => formatA1(a, null));
    const rest = areas.length > AREAS ? ` and ${areas.length - AREAS} more areas` : "";
    return [`${said}, and ${more.length} more like it: ${areas.slice(0, AREAS).join(", ")}${rest}`];
  });
}
