// A fill carries the rules over what it copies: Excel's fill copies its source's conditional formats and validation;
// so does sheet.fill.
import { describe, expect, test } from "vitest";
import type { SheetKey } from "@agentic-office/types";
import { partXml } from "../opc/index.ts";
import { applySheetOps, type SheetCellOp } from "./index.ts";
import { at, book, context, range, row, sheetData } from "./ops.fixture.ts";

const f = (ref: string, formula: string, v: number): [string, string] => [
  ref,
  `<f>${formula}</f><v>${v}</v>`,
];
const n = (ref: string, v: number): [string, string] => [ref, `<v>${v}</v>`];

function items() {
  const rows = [2, 3, 4, 5, 6, 7].map((r) =>
    row(r, r <= 4 ? [n(`A${r}`, r), f(`B${r}`, `A${r}*2`, r * 2)] : [n(`A${r}`, r)]),
  );
  return book({
    sheets: [
      {
        name: "Items",
        body:
          sheetData(...rows) +
          '<conditionalFormatting sqref="B2:B4"><cfRule type="cellIs" priority="1" operator="greaterThan"><formula>5</formula></cfRule></conditionalFormatting>' +
          '<dataValidations count="1"><dataValidation type="decimal" operator="greaterThanOrEqual" sqref="B2:B4"><formula1>0</formula1></dataValidation></dataValidations>',
      },
    ],
  });
}

const fill = (): SheetCellOp => ({
  op: "fill",
  fills: [{ range: range(5, 2, 7, 2), like: at(4, 2) }],
});

describe("a fill carries its source's rules", () => {
  test("a conditional format and a validation over the copied cell grow to the filled cells, and the result says so", async () => {
    const o = await applySheetOps(items(), [fill()], context());
    if (!o.ok) throw new Error(o.reason.code);
    const part = o.next.model.sheets.find((s) => s.key === (1 as SheetKey))?.part ?? "";
    const r = partXml(o.next.doc, part);
    const text = r !== undefined && r.ok ? r.xml.text : "";
    expect({
      conditional: /<conditionalFormatting sqref="([^"]+)"/u.exec(text)?.[1],
      validation: /<dataValidation [^>]*sqref="([^"]+)"/u.exec(text)?.[1],
      notes: o.notes.filter((x) => x.note === "rule_extended"),
    }).toEqual({
      conditional: "B2:B7",
      validation: "B2:B7",
      notes: [
        { note: "rule_extended", what: "conditional", from: "Items!B2:B4", to: "Items!B2:B7" },
        { note: "rule_extended", what: "validation", from: "Items!B2:B4", to: "Items!B2:B7" },
      ],
    });
  });
});
