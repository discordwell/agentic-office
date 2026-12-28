// A row added at the end of a list by a `+ |` line joins the names and the table that end at the list's last row, and
// the guide says so where it speaks of row lines; a row line with the next number does so too, and past an empty row not.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Crew": teams and their heads in rows 2 to 9, the name Heads over the heads, and their sum on sheet Sums. */
function crew(): string {
  const s = new XSheet("Crew");
  s.line(1, 1, [{ v: "Team" }, { v: "Heads" }, { v: "Rate" }]);
  for (let r = 2; r <= 9; r++) s.line(r, 1, [{ v: `Team ${r}` }, { v: r - 1 }, { v: 15 + r }]);
  const sums = new XSheet("Sums");
  sums.line(1, 1, [{ v: "All heads" }, { f: "SUM(Heads)", v: 36 }]);
  const names = [{ name: "Heads", formula: "Crew!$B$2:$B$9" }];
  return written("Crew.xlsx", writeXlsx({ title: "Crew", sheets: [s, sums], names, date1904: false }));
}

/** What the name Heads refers to and its sum shows once `line` stands under row 9's line and is saved. */
async function heads(line: string): Promise<{ guide: string; ref: string; sum: number }> {
  const file = crew();
  const opened = await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "sheets/Crew.md");
  const text = readFileSync(path, "utf8");
  expect(text).toMatch(/^9 \| Team 9 .*$/mu);
  writeFileSync(path, text.replace(/^(9 \| Team 9 .*)$/mu, `$1\n${line}`));
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit, saved.text).toBe(0);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const v = m.model.sheets[1]?.cells.get(1, 2)?.cached;
  return { guide: opened.text, ref: m.model.names[0]?.formula ?? "", sum: v?.kind === "number" ? v.n : 0 };
}

it("the guide says that a `+ |` line under a list's last row joins the names and tables that end there, and it does", async () => {
  const { guide, ref, sum } = await heads("+ | Yard | 4 | 20");
  expect(guide).toContain(
    "under a list's last row it joins the names and tables that end there, as a line with the next number does",
  );
  expect({ ref, sum }).toEqual({ ref: "Crew!$B$2:$B$10", sum: 40 });
});

it("a row line with the next number does too, as the guide says", async () => {
  const { ref, sum } = await heads("10 | Yard | 4 | 20");
  expect({ ref, sum }).toEqual({ ref: "Crew!$B$2:$B$10", sum: 40 });
});

it("one past an empty row does not", async () => {
  const { ref, sum } = await heads("11 | Yard | 4 | 20");
  expect({ ref, sum }).toEqual({ ref: "Crew!$B$2:$B$9", sum: 36 });
});

it("one put in over the total right under the list joins a name and a lookup that run from its header row", async () => {
  const s = new XSheet("Crew");
  s.line(1, 1, [{ v: "Team" }, { v: "Heads" }]);
  for (let r = 2; r <= 5; r++) s.line(r, 1, [{ v: `Team ${r}` }, { v: r }]);
  s.line(6, 1, [{ v: "Total" }, { f: "SUM(B2:B5)", v: 14 }]);
  const sums = new XSheet("Sums");
  sums.line(1, 1, [{ v: "Yard" }, { f: 'IFERROR(VLOOKUP("Yard",Crew!$A$1:$B$5,2,FALSE),0)', v: 0 }]);
  const names = [{ name: "List", formula: "Crew!$A$1:$B$5" }];
  const file = written("Crew.xlsx", writeXlsx({ title: "Crew", sheets: [s, sums], names, date1904: false }));
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const path = join(`${file}.ao`, "sheets/Crew.md");
  writeFileSync(path, readFileSync(path, "utf8").replace(/^6 \| Total/mu, "+ | Yard | 4\n6 | Total"));
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit, saved.text).toBe(0);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  expect(m.model.names[0]?.formula).toBe("Crew!$A$1:$B$6");
  expect(m.model.sheets[0]?.cells.get(7, 2)?.formula?.stored).toBe("SUM(B2:B6)");
  expect(m.model.sheets[1]?.cells.get(1, 2)?.cached).toMatchObject({ kind: "number", n: 4 });
});
