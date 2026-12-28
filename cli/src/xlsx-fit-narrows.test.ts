// `fit` never leaves a column narrower than its longest value needs, nor narrower than it was when that value needs
// more than a fit gives; and the receipt's word for each fitted column is true: widened or narrowed, as it went.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** The width of a column of the saved file's first sheet. */
function widthOf(file: string, col: number): number | undefined {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return s?.cols.get(col)?.size ?? s?.defaultWidth;
}

const LONG = "the jetty and chandlery restoration guild of the eastern shore and the towpath, number 1";

/** Sheet "Guilds": A 66 wide, one name in it longer than a fit gives; B 20 wide over short words; C 8 over a long one. */
function guilds(): XSheet {
  const s = new XSheet("Guilds");
  s.cols.push({ min: 1, max: 1, width: 66 }, { min: 2, max: 2, width: 20 }, { min: 3, max: 3, width: 8 });
  s.line(1, 1, [{ v: "Guild" }, { v: "Rank" }, { v: "Note" }]);
  s.line(2, 1, [{ v: LONG }, { v: "tally" }, { v: "meets on the first of each month" }]);
  s.line(3, 1, [{ v: "the rope walk" }, { v: "tally" }, { v: "none" }]);
  return s;
}

describe("a fit line", () => {
  it("keeps a column whose text needs more than a fit gives, and says widened or narrowed as each went", async () => {
    const file = bookFile("Guilds.xlsx", [guilds()]);
    await runAo(["open", file], NO_RENDERER);
    const format = join(`${file}.ao`, "format.md");
    const was = readFileSync(format, "utf8");
    expect(was).toMatch(/^widths: A 66 · B 20 · C 8$/mu);
    writeFileSync(format, was.replace(/^widths: A 66 · B 20 · C 8$/mu, "widths: A:C fit"));
    const saved = await runAo(["save", file], NO_RENDERER);
    const word = /column (\w) (?:fitted to its cells: )?(widened|narrowed) from (\d+) to (\d+)/gu;
    const said = [...saved.text.matchAll(word)];
    expect({
      exit: saved.exit,
      a: widthOf(file, 1),
      b: (widthOf(file, 2) ?? 99) < 20,
      c: (widthOf(file, 3) ?? 0) > 8,
      untrue: said.filter(([, , how, from, to]) => (how === "widened") !== Number(to) > Number(from)),
      words: said.map(([, col, how]) => `${col ?? ""} ${how ?? ""}`),
    }).toEqual({ exit: 0, a: 66, b: true, c: true, untrue: [], words: ["B narrowed", "C widened"] });
  });
});
