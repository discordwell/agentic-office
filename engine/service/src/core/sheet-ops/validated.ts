// A constant written where its cell's data validation does not take it: the receipt notes the cell, the value and the
// rule, one note per validation, so the model can pick a value the list or the bounds allow. Excel's check guards a
// person's typing only, so the write stands.
import { formatA1, type CellAt } from "@agentic-office/types";
import { ruleText, takes, validationAt, type Sent } from "../regions/validations.ts";
import type { SheetModel } from "../sml/index.ts";
import { renderNumber } from "../sml/numfmt.ts";
import { addressAt, type PlanContext } from "./context.ts";
import type { SentValue } from "./values.ts";

function sentOf(
  v: SentValue,
  date1904: boolean,
): { readonly value: Sent; readonly text: string } | null {
  switch (v.kind) {
    case "number":
      return { value: { kind: "number", n: v.n }, text: String(v.n) };
    case "date": {
      const n = { kind: "number", n: v.n } as const;
      const r = renderNumber(n, v.time ? "yyyy-mm-dd hh:mm" : "yyyy-mm-dd", date1904);
      return { value: n, text: "shown" in r ? r.shown : String(v.n) };
    }
    case "text":
      return { value: { kind: "text", s: v.s }, text: v.s };
    case "bool":
      return { value: { kind: "bool", b: v.b }, text: v.b ? "TRUE" : "FALSE" };
    case "empty":
    case "formula":
      return null;
  }
}

/** Notes the write of `v` at `at` when the cell's validation does not take it; a later cell counts on the first's. */
export function noteValidation(
  ctx: PlanContext,
  sheet: SheetModel,
  at: CellAt,
  v: SentValue,
): void {
  const rule = validationAt(sheet, at.row, at.col);
  const sent = sentOf(v, ctx.model.date1904);
  if (rule === null || sent === null || takes(ctx.model, sheet, rule, sent.value, at) !== false) return;
  const range = rule.at.map((a) => formatA1(a, sheet.name)).join(" ");
  const i = ctx.notes.findIndex((n) => n.note === "outside_validation" && n.range === range);
  const held = ctx.notes[i];
  if (held?.note === "outside_validation") {
    ctx.notes[i] = { ...held, cells: held.cells + 1 };
    return;
  }
  ctx.notes.push({
    note: "outside_validation",
    at: addressAt(ctx.model, at),
    sent: sent.text,
    cells: 1,
    range,
    rule: ruleText(ctx.model, sheet, rule),
  });
}
