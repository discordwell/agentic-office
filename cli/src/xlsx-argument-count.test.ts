// A formula that gives a function more or fewer arguments than it takes is not written, and the receipt says how many
// it takes. It was written with no value, and one such could leave every other formula of the save without its value.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** The save of `formulas` in F2, F3 and on, in a book of three looms, their sheds in B and their yards in C and D. */
async function saved(formulas: readonly string[]): Promise<{ exit: number; text: string; sheet: string }> {
  const s = new XSheet("Looms");
  s.line(1, 1, [{ v: "Loom" }, { v: "Shed" }, { v: "Spring" }, { v: "Autumn" }]);
  const looms: [string, string, number, number][] = [
    ["Heddle", "upper", 7, 9],
    ["Shuttle", "lower", 9, 14],
    ["Reed", "upper", 12, 11],
  ];
  looms.forEach((l, k) => s.line(k + 2, 1, l.map((v) => ({ v }))));
  const file = bookFile("Looms.xlsx", [s]);
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "sheets/Looms.md");
  const lines = formulas.map((f, k) => `F${k + 2}: ${f}\n`).join("");
  writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${lines}`);
  const r = await runAo(["save", file], NO_RENDERER);
  return { exit: r.exit, text: r.text, sheet: readFileSync(path, "utf8") };
}

it.each([
  ["=ROUND(C2)", "gives ROUND 1 argument, where it takes 2 arguments"],
  ["=C2+IF()", "gives IF no argument, where it takes 2 to 3"],
  ["=TODAY(1)", "gives TODAY 1 argument, where it takes none"],
  ["=MAX()", "gives MAX no argument, where it takes at least 1 argument"],
  ["=SUM(ABS(C2,D2),1)", "gives ABS 2 arguments, where it takes 1 argument"],
  [
    '=COUNTIFS(B2:B4,"upper",C2:C4)',
    "gives COUNTIFS 3 arguments, the last without the one that goes with it: write it as COUNTIFS(range, test, range, test)",
  ],
  [
    '=IFS(C2>8,"long",C2>4)',
    "gives IFS 3 arguments, the last without the one that goes with it: write it as IFS(condition, value, condition, value)",
  ],
])("%s is refused with what its function takes", async (formula, gives) => {
  const r = await saved([formula]);
  expect(r.exit).toBe(1);
  expect(r.text).toContain(`not written, since ${formula} ${gives}`);
  expect(r.sheet).toContain(`F2: ${formula}\n`);
});

it("one with an argument too many leaves the save's other formulas their values", async () => {
  const r = await saved(["=CORREL(C2:C4,D2:D4,C2:C4)", "=SUM(C2:C4)"]);
  expect(r.exit).toBe(1);
  expect(r.text).toContain("gives CORREL 3 arguments, where it takes 2 arguments");
  expect(r.sheet).toContain("=SUM(C2:C4) → 28");
});

it("arguments left out where a function lets them be are no fault", async () => {
  const formulas = [
    "=IF(C2>8,D2)",
    '=SWITCH(B2,"upper",1,"lower",2,3)',
    "=IF(C2>8,,D2)",
    "=INDEX(C2:D4,2,)",
    "=ROUND(C2,)",
    "=LOG(100)",
    "=PMT(0.01,12,100)",
    "=RAND()*0",
  ];
  const r = await saved(formulas);
  expect(r.exit, r.text).toBe(0);
});
