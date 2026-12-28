// Sheets of one layout, one a week, each reading a time out of a text of its own at the same address: each cell stores
// what its own sheet's text says.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);
const NO_RENDERER = { PATH: "" };

const WEEKS: readonly (readonly [string, string, string])[] = [
  ["Tarn", "at 07:00", "1/2"],
  ["Quoin", "at 09:30", "5%"],
  ["Hoist", "at 21:15", "3,400"],
];

it("reads the text of a cell's own sheet where another sheet has a formula at the same address", async () => {
  const sheets = WEEKS.map(([name, begin, share]) => {
    const s = new XSheet(name);
    s.line(1, 1, [{ v: "Begins" }, { v: "Share" }, { v: "Hour" }, { v: "Typed" }]);
    s.line(2, 1, [{ v: begin }, { v: `[${share}]` }]);
    return s;
  });
  const file = bookFile("Weeks.xlsx", sheets);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  for (const [name] of WEEKS) {
    const path = join(`${file}.ao`, `sheets/${name}.md`);
    const lines = ["C2: =TIMEVALUE(MID(A2,4,5))*24", "C3: =RIGHT(A2,5)*24", 'D2: =MID(B2,2,LEN(B2)-2)*1'];
    writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${lines.join("\n")}\n`);
  }
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit, saved.text).toBe(0);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const stored = m.model.sheets.map((s) =>
    [s.cells.get(2, 3), s.cells.get(3, 3), s.cells.get(2, 4)].map((c) =>
      c?.cached?.kind === "number" ? Number(c.cached.n.toFixed(9)) : (c?.cached ?? null),
    ),
  );
  const january = Math.round((Date.UTC(new Date().getUTCFullYear(), 0, 2) - Date.UTC(1899, 11, 30)) / 86400000);
  expect(stored).toEqual([
    [7, 7, january],
    [9.5, 9.5, 0.05],
    [21.25, 21.25, 3400],
  ]);
});
