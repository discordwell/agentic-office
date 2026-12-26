// ao check on words that begin with "=", which a script puts down as a formula and Excel shows as #NAME?.
import { afterEach, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

/** A sheet of what a boat cost, with `how` beside the sum. */
function costs(...how: XCell[]): string {
  const s = new XSheet("Costs");
  s.line(1, 1, [{ v: "What" }, { v: "Pounds" }, { v: "How" }]);
  [["Hull paint", 410], ["New sails", 1250], ["Moorings", 380]].forEach(([what = "", pounds = 0], k) => s.line(k + 2, 1, [{ v: what }, { v: pounds }]));
  how.forEach((cell, k) => s.line(5 + k, 1, [{ v: "In all" }, { f: "SUM(B2:B4)", v: 2040 }, cell]));
  return bookFile("Costs.xlsx", [s], [{ name: "Pounds", formula: "Costs!$B$2:$B$4" }, { name: "Sails", formula: "Costs!$A$3:$C$3" }]);
}
async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => /^- .*C[56]/u.test(l) && !l.includes("holds a stored value"));
}

it("names words that a script put down as a formula, once, whatever error stands in the file for them", async () => {
  const line = '- sheet "Costs", C5: it holds words that begin with "=", which Excel takes for a formula and shows as an error: `=hull paint + sails + moorings`. Write it as text (openpyxl: cell.data_type = "s" once the value is set), or without the "=".';
  expect(await said(costs({ f: "hull paint + sails + moorings", v: 0, t: "e", e: "#NAME?" } as never), costs({ v: "" }))).toEqual([line]);
  expect(await said(costs({ f: "hull paint + sails + moorings", v: 1 }), costs({ v: "" }))).toEqual([line]);
});

it("takes no formula for words: names that meet, texts in quotes, a function's arguments", async () => {
  for (const f of ["Pounds Sails", 'IF(B5>0,"paid in full","still to pay")', "SUM(B2:B4 B3:B3)", "B2 + B3", "Pounds  Sails+1"]) expect(await said(costs({ f, v: 1250 }), costs({ v: "" }))).toEqual([]);
  const stood = costs({ f: "hull paint + sails", v: 1 });
  expect(await said(costs({ f: "hull paint + sails", v: 1 }), stood)).toEqual([]);
});
