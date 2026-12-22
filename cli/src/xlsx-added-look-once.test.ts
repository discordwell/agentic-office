// A column filled down beside a table says once whose look its cells took, however often the looks beside it change, and
// says it of no cell that took none: a date beside a number gives it nothing but its heading's look.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet, type XStyle } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const HEAD: XStyle = { font: { bold: true } };
const DATE: XStyle = { numFmt: "d mmm yyyy" };
const BOATS = ["Skiff", "Punt", "Canoe", "Dory", "Skiff two", "Punt two", "Canoe two", "Dory two", "Skiff three"];

/** Sheet "Piers": rows 2 to 10 of a boat, its length and the day it is paid to, every third day still open. */
function piers(day: XStyle): XSheet {
  const s = new XSheet("Piers");
  s.line(1, 1, ["Boat", "Length", "Paid to"].map((v) => ({ v, s: HEAD })));
  BOATS.forEach((boat, k) =>
    s.line(k + 2, 1, [
      { v: boat },
      { v: 4 + k / 2 },
      k % 3 === 1 ? { v: "to be agreed" } : { v: 48000 + k * 37, s: day },
    ]),
  );
  return s;
}

/** The lines of the receipt that name whose look cells took, after the sheet is saved with `lines` and `looks`. */
async function tookLines(sheet: XSheet, lines: readonly string[], looks: readonly string[] = []): Promise<string[]> {
  const file = bookFile("Piers.xlsx", [sheet]);
  await runAo(["open", file], NO_RENDERER);
  const [path, format] = [join(`${file}.ao`, "sheets", "Piers.md"), join(`${file}.ao`, "format.md")];
  writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${lines.join("\n")}\n`);
  if (looks.length > 0) writeFileSync(format, `${readFileSync(format, "utf8").trimEnd()}\n${looks.join("\n")}\n`);
  const done = await runAo(["save", file], NO_RENDERER);
  expect(done.text).toContain("Saved Piers.xlsx");
  return done.text.split("\n").filter((l) => /\btook (?:the|that)\b/u.test(l));
}

const FEES = ["D1: Fee", "D2:D10: =B2*40"];

it("names a filled column once where the looks beside it change every third row", async () => {
  expect(await tookLines(piers({ ...DATE, fill: "DDEBDD" }), FEES)).toEqual([
    "- Piers!D1:D10 took the look of B1:C10 beside them, each of a cell in its row",
  ]);
});

it("names one column of looks where each row's cell of its kind stands in it", async () => {
  const days = piers({ ...DATE, fill: "DDEBDD" });
  expect(await tookLines(days, ["D1: Note", ...BOATS.map((_, k) => `D${k + 2}: seen`)])).toEqual([
    "- Piers!D1:D10 took the look of C1:C10 beside them",
  ]);
});

it("says no look was taken from a date's format, which a number beside it does not take", async () => {
  expect(await tookLines(piers(DATE), FEES)).toEqual(["- Piers!D1 took the look of C1 beside it"]);
});

it("says it of the cells with no look of their own where a format line of the save gives some of them another", async () => {
  expect(await tookLines(piers({ ...DATE, fill: "DDEBDD" }), FEES, ["D5:D6: fill FFF2CC"])).toEqual([
    "- the cells written in Piers!D1:D10 with no look of their own took that of B1:C10 beside them, each of a cell in its row",
  ]);
});
