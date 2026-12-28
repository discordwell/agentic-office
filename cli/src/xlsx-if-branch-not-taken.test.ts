// A text a formula converts only in the branch of an IF its condition does not take, as
// IF(ISTEXT(A2),TIMEVALUE(SUBSTITUTE(A2,".",":")),A2) over a time typed as a number: Excel never reads it, so the
// cell is worked out and stored. The branch the condition takes is still read as Excel reads it.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

it("works out a formula whose text to convert sits in a branch its IF does not take", async () => {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Tarn rota.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const lines = [
    "A1: start",
    "A2: 22:00",
    "A3: '21.30",
    "A4: 06:30",
    'B2: =IF(ISTEXT(A2),TIMEVALUE(SUBSTITUTE(A2,".",":")),A2)',
    'B3: =IF(ISTEXT(A3),TIMEVALUE(SUBSTITUTE(A3,".",":")),A3)',
    'B4: =IF(ISNUMBER(A4),A4,TIMEVALUE(SUBSTITUTE(A4,".",":")))',
    "C2: =B2*24",
    "C3: =B3*24",
    "C4: =B4*24",
    "C5: =SUM(C2:C4)",
  ];
  writeFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), `# Sheet1\n${lines.join("\n")}\n`);
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit).toBe(0);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const hours = [2, 3, 4, 5].map((row) => {
    const v = m.model.sheets[0]?.cells.get(row, 3)?.cached;
    return v?.kind === "number" ? Math.round(v.n * 100) / 100 : "(none)";
  });
  expect(hours).toEqual([22, 21.5, 6.5, 50]);
  expect(saved.text).not.toContain("no stored value");
});
