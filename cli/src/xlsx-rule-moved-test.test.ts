// A conditional format whose test reads its own cells, `when D2>0` on D2:D5, keeps testing each cell by its own when
// its line names ranges that start at another cell: the file holds the test as the new first cell reads it, and the
// receipt says so. The refusal of a changed test says what a cell of another range is tested by. A test of a fixed
// column is the same from every cell.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "./xlsx/layout.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Larder": a crock a row, its stock in B and C and what to order in D, highlighted by `formula`. */
function larder(formula: string): XSheet {
  const s = new XSheet("Larder");
  s.line(1, 1, ["Crock", "Held", "Wanted", "Order"].map((v) => ({ v })));
  for (const [k, n] of [2, 0, 5, 0].entries())
    s.line(k + 2, 1, [{ v: `Cruet ${k + 1}` }, { v: 7 }, { v: 7 + n }, { v: n }]);
  s.conditional.push({ sqref: "D2:D5", formula, dxf: "good" });
  return s;
}

/** The book saved with its rule's line rewritten by `change`: the exit, the receipt and the saved rule. */
async function saved(
  formula: string,
  change: (line: string) => string,
): Promise<{ exit: number; receipt: string; rule: string }> {
  const file = bookFile("Larder.xlsx", [larder(formula)]);
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "format.md");
  const was = readFileSync(path, "utf8");
  const line = /^conditional D2:D5: .*$/mu;
  expect(was).toMatch(line);
  writeFileSync(path, was.replace(line, change));
  const r = await runAo(["save", file], NO_RENDERER);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const c = m.model.sheets[0]?.conditional[0];
  const areas = c?.at.map((a) => `${a.left}:${a.top}-${a.right}:${a.bottom}`).join(" ");
  return { exit: r.exit, receipt: r.text, rule: `${areas} ${c?.rules[0]?.formulas.join()}` };
}

it("keeps each cell tested by its own where the line names ranges that start left of the rule", async () => {
  const { exit, receipt, rule } = await saved("D2>0", (l) => l.replace("D2:D5", "D2:D5, A2:C5"));
  expect(exit).toBe(0);
  expect(rule).toBe("1:2-3:5 4:2-4:5 A2>0");
  expect(receipt).toContain("each cell tested by its own cells as before: its line reads `when A2>0`, the test of A2");
});

it("leaves the test as it is where the ranges start at the same cell", async () => {
  const { rule, receipt } = await saved("D2>0", (l) => l.replace("D2:D5", "D2:D3"));
  expect(rule).toBe("4:2-4:3 D2>0");
  expect(receipt).not.toContain("tested by its own cells");
});

it("leaves a test of a fixed column as it is", async () => {
  const { rule } = await saved("$D2>0", (l) => l.replace("D2:D5", "A2:D5"));
  expect(rule).toBe("1:2-4:5 $D2>0");
});

it("says with the advice to name other ranges what their cells are tested by", async () => {
  const { exit, receipt } = await saved("D2>0", (l) => l.replace("D2:D5", "A2:D5").replace("D2>0", "$D2>0"));
  expect(exit).toBe(1);
  expect(receipt).toContain("with other ranges if you want, each new cell tested by its own cells, E2 by E2>0 and not by D2>0");
});
