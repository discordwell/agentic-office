// Data validations: a model must see a drop-down list to type values on it. A read shows each validation's rule, and
// a write of a value the rule does not take says so in its receipt, and stands.
import { describe, expect, test } from "vitest";
import type { DraftRev, FileId } from "@agentic-office/types";
import { projectWorkbook, type ReadContext } from "../regions/index.ts";
import { applySheetOps, type SheetCellOp } from "./index.ts";
import { book, context, range, row, sheetData, type Book } from "./ops.fixture.ts";

const t = (ref: string, s: string): [string, string, string] => [
  ref,
  `<is><t>${s}</t></is>`,
  't="inlineStr"',
];
const RULES =
  '<dataValidations count="3">' +
  '<dataValidation type="list" allowBlank="1" sqref="A23:A37"><formula1>"Venue hire,Travel,Other"</formula1></dataValidation>' +
  '<dataValidation type="whole" operator="between" sqref="E9:E18"><formula1>1</formula1><formula2>12</formula2></dataValidation>' +
  '<dataValidation type="list" sqref="C5"><formula1>Lists!$A$1:$A$3</formula1></dataValidation>' +
  "</dataValidations>";

function budget(): Book {
  return book({
    sheets: [
      {
        name: "Budget",
        body: `${sheetData(
          row(1, [t("A1", "Project budget")]),
          row(5, [t("A5", "Lead"), t("B5", "Kind")]),
          row(8, [t("A8", "Post"), t("E8", "Months")]),
          row(22, [t("A22", "Category"), t("B22", "Description")]),
        )}${RULES}`,
      },
      {
        name: "Lists",
        body: sheetData(
          row(1, [t("A1", "Alpha")]),
          row(2, [t("A2", "Beta")]),
          row(3, [t("A3", "Gamma")]),
        ),
      },
    ],
  });
}

const render: ReadContext["render"] = {
  surface: "mcp",
  call: (tool, input) => `${tool} ${JSON.stringify(input)}`,
  name: (tool) => tool,
  names: (prose) => prose,
};

function readText(b: Book): string {
  const r = projectWorkbook(
    b.model,
    { sheet: "Budget" },
    {
      doc: "budget.xlsx",
      file: "budget" as FileId,
      draft: 0 as DraftRev,
      engine: { agreed: 0, formulas: 0, untrusted: [], state: "not_computed" },
      changedSinceBase: [],
      arm: { view: "x_a", classes: true },
      budgetChars: 16_000,
      render,
    },
  );
  if (!r.ok) throw new Error(r.refusal.code);
  return r.text;
}

const set = (r: number, c: number, value: unknown): SheetCellOp =>
  ({ op: "set_cells", items: [{ at: range(r, c), value }] }) as SheetCellOp;

describe("a sheet's data validations", () => {
  test("a read shows each rule: a list's values, a range list's source and values, a number's bounds", () => {
    const lines = readText(budget())
      .split("\n")
      .filter((l) => l.startsWith("  validation "));
    expect(lines).toEqual([
      "  validation A23:A37 · list: Venue hire, Travel, Other",
      "  validation E9:E18 · whole number between 1 and 12",
      "  validation C5 · list from Lists!$A$1:$A$3: Alpha, Beta, Gamma",
    ]);
  });

  test("a value off the list or out of bounds is written and noted, one note per rule; a value it takes is not", async () => {
    const ops = [
      set(23, 1, "Premises"),
      set(24, 1, "Volunteer costs"),
      set(25, 1, "Travel"),
      set(9, 5, 13),
      set(10, 5, 7),
      set(5, 3, "Beta"),
    ];
    const o = await applySheetOps(budget(), ops, context());
    if (!o.ok) throw new Error(o.reason.code);
    expect(o.notes.filter((n) => n.note === "outside_validation")).toEqual([
      {
        note: "outside_validation",
        at: "Budget!A23",
        sent: "Premises",
        cells: 2,
        range: "Budget!A23:A37",
        rule: "list: Venue hire, Travel, Other",
      },
      {
        note: "outside_validation",
        at: "Budget!E9",
        sent: "13",
        cells: 1,
        range: "Budget!E9:E18",
        rule: "whole number between 1 and 12",
      },
    ]);
  });
});
