// Rows go in with `+ |` lines, and the lines that name a range are written to the new last row, as the sheet's file then
// reads: a new column's formula, the filter buttons, a conditional format and a drop-down list end at the last row with
// data, never the inserted rows further on. A formula an agent runs past the last row with data itself, so that a key of
// no row shows there, is written as asked and named in the receipt. Everything is read from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { formatA1 } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const GATES = [["Wicket", 3], ["Hurdle", 5], ["Lychgate", 0], ["Bridle", 4], ["Kissing", 2]] as const;

/** Sheet "Gates" under a title: a gate, its rungs and a grade on rows 4 to 8, with filter buttons, a rule and a list. */
async function opened(): Promise<string> {
  const s = new XSheet("Gates");
  s.put(1, 1, { v: "Gates by rungs" });
  s.line(3, 1, [{ v: "Gate" }, { v: "Rungs" }, { v: "Grade" }]);
  GATES.forEach(([gate, rungs], k) => s.line(4 + k, 1, [{ v: gate }, { v: rungs }, { v: "b" }]));
  s.autoFilter = "A3:C8";
  s.conditional.push({ sqref: "B4:B8", formula: "B4>4", dxf: "good" });
  s.validations.push({ sqref: "C4:C8", type: "list", formula1: '"a,b,c"' });
  const file = bookFile("Gates.xlsx", [s]);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  return file;
}

/** A file of the folder with each [from, to] put in place, once. */
function edit(file: string, path: string, swaps: readonly (readonly [string | RegExp, string])[]): void {
  const at = join(`${file}.ao`, path);
  let text = readFileSync(at, "utf8");
  for (const [from, to] of swaps) {
    expect(text).toMatch(from);
    text = text.replace(from, to);
  }
  writeFileSync(at, text);
}
const sheet = (file: string, ...swaps: (readonly [string | RegExp, string])[]): void =>
  edit(file, "sheets/Gates.md", swaps);

/** What the saved sheet holds: the formulas of column D by row, and the ranges of its filter, rule and list. */
function held(file: string): Record<string, unknown> {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  const s = typeof m === "string" ? undefined : m.model.sheets[0];
  if (s === undefined) throw new Error("the workbook does not open");
  const formulas: string[] = [];
  for (let row = 1; row <= 40; row++) {
    const f = s.cells.get(row, 4)?.formula;
    if (f != null) formulas.push(`D${row}: =${f.stored}`);
  }
  const at = (rules: readonly { readonly at: readonly Parameters<typeof formatA1>[0][] }[]): string[] =>
    rules.flatMap((r) => r.at.map((a) => formatA1(a, null)));
  return {
    formulas,
    filter: s.autoFilter === null ? null : formatA1(s.autoFilter, null),
    rule: at(s.conditional),
    list: at(s.validations),
  };
}

const LAST = /^(8 \| Kissing \| 2 \| b.*)$/mu;
const HEAD = /^3 \| Gate \| Rungs \| Grade$/mu;
const formulas = (from: number, to: number): string[] =>
  Array.from({ length: to - from + 1 }, (_, k) => `D${from + k}: =A${from + k}&"_"&B${from + k}`);

describe("rows inserted with the ranges written to the new last row", () => {
  it("end a new column's formula, the filter, a rule and a list at the last row with data", async () => {
    const file = await opened();
    sheet(
      file,
      [LAST, "$1\n+ | Plank | 1 | c\n+ | Turnstiles | 6 | a"],
      [HEAD, '3 | Gate | Rungs | Grade | Key\nD4:D10: =A4&"_"&B4'],
      ["# filter buttons on A3:C8", "# filter buttons on A3:D10"],
    );
    edit(file, "format.md", [
      [/^conditional B4:B8: /mu, "conditional B4:B10: "],
      [/^(list|validation) C4:C8: /mu, "$1 C4:C10: "],
    ]);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
    expect(held(file)).toEqual({ formulas: formulas(4, 10), filter: "A3:D10", rule: ["B4:B10"], list: ["C4:C10"] });
    expect(saved.text).not.toContain("Not written");
    expect(saved.text).not.toContain("(new row)");
  });

  it("do so with rows inserted in two places", async () => {
    const file = await opened();
    sheet(
      file,
      [/^(5 \| Hurdle \| 5 \| b.*)$/mu, "$1\n+ | Plank | 1 | c"],
      [LAST, "$1\n+ | Turnstiles | 6 | a\n+ | Rungs | 7 | a"],
      [HEAD, '3 | Gate | Rungs | Grade | Key\nD4:D11: =A4&"_"&B4'],
      ["# filter buttons on A3:C8", "# filter buttons on A3:D11"],
    );
    const saved = await runAo(["save", file], NO_RENDERER);
    expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
    expect(held(file)).toMatchObject({ formulas: formulas(4, 11), filter: "A3:D11" });
  });
});

describe("a formula written past the last row with data", () => {
  it("is named in the receipt with the line that ends there", async () => {
    const file = await opened();
    sheet(file, [HEAD, '3 | Gate | Rungs | Grade | Key\nD4:D11: =A4&"_"&B4']);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(saved.text).toMatch(/^Formulas past the last row with data:\n- Gates D9:D11: .*`D4:D8: =A4&"_"&B4`/mu);
    sheet(file, ['D4:D11: =A4&"_"&B4', 'D4:D8: =A4&"_"&B4']);
    const again = await runAo(["save", file], NO_RENDERER);
    expect({ exit: again.exit, text: again.text }).toMatchObject({ exit: 0 });
    expect(held(file)).toMatchObject({ formulas: formulas(4, 8) });
    expect(again.text).not.toContain("Formulas past");
  });

  it("is not named where it shows nothing there, where its rows are named, nor where all are still to be filled", async () => {
    const file = await opened();
    sheet(
      file,
      [HEAD, '3 | Gate | Rungs | Grade | Key\nD4:D11: =IF(A4="","",A4&"_"&B4)'],
      [/$/u, "\nF13: Length\nG13: Doubled\nG14:G19: =F14*2\n"],
      [/$/u, "\nI23: Month\nJ23: Passed\nK23: So far\nI24: One\nI25: Two\nI26: Three\nJ24: 12\nK24:K26: =SUM(J$24:J24)\n"],
      [/$/u, "\nM23: Month\nN23: Passed\nO23: Twofold\nM24: One\nM25: Two\nN24: 12\nO24:O25: =N24*2\n"],
    );
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(saved.text).not.toContain("Formulas past");
  });
});
