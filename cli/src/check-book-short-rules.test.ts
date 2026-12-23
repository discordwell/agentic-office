// ao check on a colour rule that ended with the formulas of its column, which a change filled on down.
import { afterEach, expect, it } from "vitest";
import type { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile, shortColumn } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

/** 30 rows, with a formula in the first `valued` of them, under a rule that ends at `ruled`. */
function items(valued: number, ruled: string): XSheet {
  const s = shortColumn(30, valued);
  s.conditional.splice(0, 1, { sqref: ruled, formula: "C2>100", dxf: "good" });
  return s;
}
async function lines(now: XSheet, old: XSheet): Promise<string[]> {
  const { text } = await runAo(["check", bookFile("Stock.xlsx", [now]), "--against", bookFile("Stock, as it was.xlsx", [old])], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("colour rule"));
}

it("names a colour rule that ends where the formulas ended before they were filled on", async () => {
  expect(await lines(items(30, "C2:C13"), items(12, "C2:C13"))).toEqual([
    '- sheet "Items", rows 14 to 31: the formulas run on down there now, and the colour rule of C2:C13 still ends where they ended before. Set the rule on C2:C31.',
  ]);
});

it("says nothing where the rule goes on too, ended elsewhere, or ends now as it did beside formulas that stood", async () => {
  expect(await lines(items(30, "C2:C31"), items(12, "C2:C13"))).toEqual([]);
  expect(await lines(items(30, "C2:C10"), items(12, "C2:C10"))).toEqual([]);
  expect(await lines(items(30, "C2:C13"), items(30, "C2:C13"))).toEqual([]);
});
