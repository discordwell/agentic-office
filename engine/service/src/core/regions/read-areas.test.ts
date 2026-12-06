// A read of several areas: columns joined by commas, such as "A:G,S" and "A:A,J:N", and cell areas joined by commas,
// read together.
import { describe, expect, test } from "vitest";
import type { SheetReadInput, SheetView } from "@agentic-office/contracts";
import type { DraftRev, FileId } from "@agentic-office/types";
import { model, row, sheetData } from "../sml/fixtures/book.fixture.ts";
import { projectWorkbook, type ReadContext } from "./index.ts";

const t = (ref: string, s: string): [string, string, string] => [
  ref,
  `<is><t>${s}</t></is>`,
  't="inlineStr"',
];
const n = (ref: string, v: number): [string, string] => [ref, `<v>${v}</v>`];

const BOOK = model({
  sheets: [
    {
      name: "Data",
      body: sheetData(
        row(1, [
          t("A1", "Item"),
          t("B1", "Qty"),
          t("C1", "Price"),
          t("D1", "Amount"),
          t("E1", "Note"),
        ]),
        ...[2, 3, 4, 5, 6].map((r) =>
          row(r, [
            t(`A${r}`, `r${r}`),
            n(`B${r}`, r),
            n(`C${r}`, 10),
            n(`D${r}`, r * 10),
            t(`E${r}`, "ok"),
          ]),
        ),
      ),
    },
    { name: "Other", body: sheetData(row(1, [n("A1", 1)])) },
  ],
});

const render: ReadContext["render"] = {
  surface: "mcp",
  call: (tool, input) => `${tool} ${JSON.stringify(input)}`,
  name: (tool) => tool,
  names: (prose) => prose,
};

function window(input: SheetReadInput): { columns: string[]; cells: string[][] } {
  const r = projectWorkbook(BOOK, input, {
    doc: "book.xlsx",
    file: "book" as FileId,
    draft: 0 as DraftRev,
    engine: { agreed: 0, formulas: 0, untrusted: [], state: "not_computed" },
    changedSinceBase: [],
    arm: { view: "x_a", classes: true },
    budgetChars: 16_000,
    render,
  });
  if (!r.ok) throw new Error(`${r.refusal.code}: ${JSON.stringify(r.refusal)}`);
  const v = r.projection.sheets[0] as Extract<SheetView, { view: "regions" }>;
  return {
    columns: [...(v.window?.columns ?? [])],
    cells: (v.window?.rows ?? []).map((x) => x.cells.map((c) => c.col)),
  };
}

describe("a read of several areas", () => {
  test("columns joined by commas show those columns and no other", () => {
    expect(window({ sheet: "Data", rows: "2-3", cols: "A:B,D" })).toEqual({
      columns: ["A Item", "B Qty", "D Amount"],
      cells: [
        ["A", "B", "D"],
        ["A", "B", "D"],
      ],
    });
  });

  test("cell areas joined by commas show their rows and their columns", () => {
    expect(window({ sheet: "Data", cells: "A2:A3,D2:E3" })).toEqual({
      columns: ["A Item", "D Amount", "E Note"],
      cells: [
        ["A", "D", "E"],
        ["A", "D", "E"],
      ],
    });
  });
});
