// A chain of formulas behind a cell ao leaves for Excel with no stored value. A later save that reaches only the last of
// them leaves it with no stored value too: the cells between hold none, and what the engine gives for them
// is not Excel's. It stored #VALUE! there, where Excel shows a text. A chain that hangs on no such cell is worked out.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

it("holds no stored value at its end where a later save reaches the end alone, and no error", async () => {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Hawsers.xlsx");
  await runAo(["new", file], NO_RENDERER);
  const sheet = join(`${file}.ao`, "sheets/Sheet1.md");
  const lines = [
    "A1: Coil",
    "A4: 7",
    "B2: 2027-04-09",
    'E2: =CELL("format",B2)&TEXT(B2,"[$-409]mmmm d")',
    'F2: =E2&"!"',
    "G2: =LEN(F2)+A4",
    "E3: =EDATE(B9,1)",
    "F3: =E3+1",
    "G3: =F3+A4",
    "E4: =B2+1",
    "F4: =E4+1",
    "G4: =F4+A4",
  ];
  writeFileSync(sheet, `${lines.join("\n")}\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  writeFileSync(sheet, readFileSync(sheet, "utf8").replace("A4: 7", "A4: 8"));
  const { exit, text } = await runAo(["save", file], NO_RENDERER);
  expect(exit, text).toBe(0);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const ends = [2, 3, 4].map((row) => m.model.sheets[0]?.cells.get(row, 7)?.cached ?? null);
  expect(ends, text).toEqual([null, null, { kind: "number", n: 46496 }]);
  expect(text).not.toContain("now show an error");
});
