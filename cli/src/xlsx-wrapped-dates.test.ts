// Excel wraps only text: a date in a cell set to wrap still shows ### when its column is too narrow for it, as a
// header of week dates in a format with words does. The sheet's line names such a column, as it names one of
// unwrapped dates; wrapped text in a narrow column wraps, and is not named.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const WEEK = { numFmt: '"Shifts from "dd mmm', wrap: true } as const;

/** Sheet "Rota": B1 and C1 week dates in a wrapped format with words, D1 a wrapped heading, each column 10 wide. */
function rota(): XSheet {
  const s = new XSheet("Rota");
  s.cols.push({ min: 2, max: 4, width: 10 });
  s.line(1, 1, [
    { v: "Name" },
    { v: 46356, s: WEEK },
    { f: "B1+7", v: 46363, s: WEEK },
    { v: "Hours over the whole month", s: { wrap: true } },
  ]);
  s.line(2, 1, [{ v: "Ada" }, { v: 30 }, { v: 32 }, { v: 62 }]);
  return s;
}

it("names a column of wrapped dates too narrow to show them, and leaves wrapped text alone", async () => {
  const file = bookFile("Rota.xlsx", [rota()]);
  expect((await runAo(["open", file], { PATH: "" })).exit).toBe(0);
  const line =
    readFileSync(join(`${file}.ao`, "sheets/Rota.md"), "utf8")
      .split("\n")
      .find((l) => l.startsWith("# too narrow in print: ")) ?? "";
  expect({
    B: /\bB 1 show ###/u.test(line),
    C: /\bC 1 show ###/u.test(line),
    D: /\bD /u.test(line),
  }).toEqual({ B: true, C: true, D: false });
});
