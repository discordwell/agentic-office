// The receipt says what the formulas a save wrote came to where their writer would want to know: a 0 from a SUMIFS that
// matches on empty cells, on row lines as on a range line, and a value other than the one its line gives after the →.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Nets": five nets with their kind and mesh count. The save adds sheet "Sums" with `lines`: its results named. */
async function results(lines: readonly string[]): Promise<string> {
  const s = new XSheet("Nets");
  s.line(1, 1, [{ v: "Net" }, { v: "Kind" }, { v: "Count" }]);
  const nets: [string, number][] = [["Seine", 40], ["Gill", 25], ["Seine", 12], ["Trawl", 7], ["Gill", 5]];
  nets.forEach(([kind, n], k) => s.line(k + 2, 1, [{ v: `N${k + 1}` }, { v: kind }, { v: n }]));
  const file = bookFile("Nets.xlsx", [s]);
  await runAo(["open", file], NO_RENDERER);
  const at = (path: string): string => join(`${file}.ao`, path);
  writeFileSync(at("book.md"), `${readFileSync(at("book.md"), "utf8").trimEnd()}\nSums\n`);
  writeFileSync(at("sheets/Sums.md"), `${lines.join("\n")}\n`);
  const { text, exit } = await runAo(["save", file], NO_RENDERER);
  expect(exit, text).toBe(0);
  return /^Results to check:\n((?:- .*\n?)*)/mu.exec(text)?.[1]?.trim() ?? "";
}

const by = (row: number): string => `=SUMIFS(Nets!C$2:C$6,Nets!B$2:B$6,$A${row})`;
const HEAD = ["## A1:B4: a row a line, its cells in columns A to B · header row 1", "1 | Kind | Count"];

describe("the results of the formulas a save wrote", () => {
  it("are named where row lines come out 0, with the empty cells they match on", async () => {
    expect(await results([...HEAD, `2 |  | ${by(2)}`, `3 |  | ${by(3)}`, "4 | All | =SUM(B2:B3)"])).toBe(
      "- Sums!B2:B4 come out 0: SUMIFS matches on empty cells, A2, A3",
    );
  });

  it("are named so for a range line too", async () => {
    expect(await results(["A1: Kind", "B1: Count", `B2:B4: ${by(2)}`])).toBe(
      "- Sums!B2:B4 come out 0: SUMIFS matches on empty cells, A2, A3, A4",
    );
  });

  it("are named where they are not what the lines give after the arrow", async () => {
    expect(await results([...HEAD, `2 | Seine | ${by(2)} → 52`, `3 | Gills | ${by(3)} → 30`, "4 | All | =SUM(B2:B3) → 82"])).toBe(
      "- Sums!B3 shows 0, not the 30 written after its →; B4 52, not 82",
    );
  });

  it("are not named where they are as written, or a check comes out 0", async () => {
    expect(await results([...HEAD, `2 | Seine | ${by(2)} → 52.00`, `3 | Gill | ${by(3)}`, "4 | Off | =SUM(B2:B3)-82"])).toBe("");
  });
});
