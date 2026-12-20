// A look line widened over a new row that took the look of the row above it sets nothing, and the receipt says so of
// the line: it was left out of the receipt without a word, as if the line had not been read.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { COMMAND_ENV, savedByCommand } from "./testing/command.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

/** Sheet "Pens": pens and their ewes, the ewes filled. */
function pens(): XSheet {
  const s = new XSheet("Pens");
  s.line(1, 1, [{ v: "Pen" }, { v: "Ewes" }]);
  const filled = { fill: "FFF2CC" };
  const rows: [string, number][] = [["Hurdle", 12], ["Wattle", 9], ["Paddock", 14]];
  for (const [k, [pen, ewes]] of rows.entries())
    s.line(k + 2, 1, [{ v: pen }, { v: ewes, s: filled }]);
  return s;
}

describe("a look line widened over a new row that has the look already", () => {
  it("is named in the receipt as no change", async () => {
    const file = bookFile("Pens.xlsx", [pens()]);
    await runAo(["open", file], COMMAND_ENV);
    const format = join(`${file}.ao`, "format.md");
    const looks = readFileSync(format, "utf8");
    expect(looks).toMatch(/^B2:B4: fill FFF2CC$/mu);
    writeFileSync(format, looks.replace(/^B2:B4: fill FFF2CC$/mu, "B2:B5: fill FFF2CC"));
    const sheet = join(`${file}.ao`, "sheets", "Pens.md");
    const rows = readFileSync(sheet, "utf8");
    expect(rows).toMatch(/^4 \| Paddock .*$/mu);
    writeFileSync(sheet, rows.replace(/^4 \| Paddock .*$/mu, "$&\n+ | Pinfold | 7"));
    const saved = await savedByCommand(file);
    expect(saved.text).not.toContain("Not written");
    expect(saved.text).toMatch(
      /^- format\.md line \d+: fill FFF2CC: no change, its cells have that look already$/mu,
    );
  });
});
