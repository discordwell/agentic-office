// A colour rule or a drop-down list typed in format.md without its line's first word, `B2:B4: red when value > 5`, or
// with its choices said another way, is the rule it says, where each was refused as no word of a look.
import { appendFileSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

/** Sheet "Kilns": three kilns, their firings and what they burn, saved with a line more in format.md. */
async function typed(line: string) {
  const s = new XSheet("Kilns");
  s.line(1, 1, ["Kiln", "Firings", "Fuel"].map((v) => ({ v })));
  [["Bottle", 4, "Ash"], ["Climbing", 9, "Oak"], ["Raku", 2, "Ash"]].forEach((r, k) => s.line(k + 2, 1, r.map((v) => ({ v }))));
  const file = bookFile("Kilns.xlsx", [s]);
  await runAo(["open", file], { PATH: "" });
  appendFileSync(join(`${file}.ao`, "format.md"), `\n## Kilns\n${line}\n`);
  const out = await runAo(["save", file], { PATH: "" });
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const [sheet] = m.model.sheets;
  if (sheet === undefined) throw new Error("no sheet");
  return { ...out, sheet, looks: readFileSync(join(`${file}.ao`, "format.md"), "utf8") };
}

describe("a colour rule's words after its cells", () => {
  it.each([
    ["B2:B4: light green fill when B2>5", /^conditional B2:B4: light green fill when B2>5$/mu],
    ["B2:B4: red text when > 5", /^conditional B2:B4: dark red font when value > 5$/mu],
    ["B2:B4: highlight red if over 5", /^conditional B2:B4: light red fill, dark red font when value > 5$/mu],
    ["conditional formatting B2:B4: red when value > 5", /^conditional B2:B4: light red fill, dark red font when value > 5$/mu],
    ["B2:B4: data bars", /^conditional B2:B4: data bar/mu],
    ["B2:B4: colour scale red to green", /^conditional B2:B4: colou?r scale/mu],
  ])("`%s` is the rule", async (line, shown) => {
    const { exit, text, sheet, looks } = await typed(line);
    expect(exit, text).toBe(0);
    expect(sheet.conditional).toHaveLength(1);
    expect(looks).toMatch(shown);
  });
});

describe("a list's choices after its cells", () => {
  it.each([
    "C2:C4: takes one of: Ash, Oak, Gas",
    "C2:C4: one of Ash, Oak or Gas",
    "C2:C4: list: Ash, Oak, Gas",
    "C2:C4: dropdown Ash, Oak, Gas",
    "C2:C4: dropdown list of Ash, Oak, Gas",
    "data validation C2:C4: list: Ash, Oak, Gas",
    "validation C2:C4: one of: Ash, Oak, Gas",
  ])("`%s` makes the list", async (line) => {
    const { exit, text, sheet } = await typed(line);
    expect(exit, text).toBe(0);
    expect(sheet.validations.map((v) => [v.type, v.formula1])).toEqual([["list", '"Ash,Oak,Gas"']]);
  });
});
