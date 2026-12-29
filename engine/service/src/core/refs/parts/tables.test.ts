import { describe, expect, test } from "vitest";
import { applied, deleteCols, refusal, type Book } from "../refs.fixture.ts";
import { tableBook } from "./parts.fixture.ts";

const A1 = (r: { top: number; left: number; bottom: number; right: number } | undefined): string =>
  r === undefined
    ? "none"
    : `${"ABCDEFG"[r.left - 1] ?? "?"}${r.top}:${"ABCDEFG"[r.right - 1] ?? "?"}${r.bottom}`;

const table = (b: Book) => b.model.sheets[0]?.tables[0];

describe("a table's columns", () => {
  test("a column deleted inside it leaves the list, and one a structured reference reads refuses", async () => {
    const b = await applied(tableBook(), [deleteCols(1, 1, ["Item"])]);
    const r = await refusal(tableBook(), [deleteCols(2, 2, ["Qty"])], "would_break_references");
    expect([
      A1(table(b)?.range),
      table(b)?.columns.map((c) => c.name),
      [...new Set(r.readers.map((x) => x.reads))],
      r.readers.length + r.more,
    ]).toEqual(["A1:C6", ["Qty", "Price", "Amount"], ["T[[#This Row],[Qty]]"], 6]);
  });
});
