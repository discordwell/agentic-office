// The receipt's line of formula cells left with no stored value gives each reason once: the cells that only read one
// of those, each another cell, are one group and not a clause a cell, so a column of them is one line a person reads.
import { writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

it("names the cells that read a cell with no value as one group, and one cell read by all by its address", async () => {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Scree tally.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const rows = Array.from({ length: 40 }, (_, k) => k + 2);
  const lines = [
    "A1: kind",
    "B1: weight",
    ...rows.flatMap((r) => [
      `A${r}: ${r % 2 === 0 ? "flax" : "hemp"}`,
      `B${r}: ${r}`,
      `C${r}: =LOOKUP(2,1/EXACT($A$2:$A${r},"flax"),$B$2:$B${r})`,
      `D${r}: =C${r}*2`,
    ]),
    "F2: =C2+1",
    "F3: =C2+2",
  ];
  writeFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), `# Sheet1\n${lines.join("\n")}\n`);
  const saved = await runAo(["save", file], NO_RENDERER);
  const line = saved.text.split("\n").find((l) => l.includes("no stored value now")) ?? "";
  expect(line).toMatch(/^82 formula cells hold no stored value now: /u);
  expect(line).toContain(
    "Sheet1!D2, Sheet1!F2, Sheet1!F3, Sheet1!D3 and 38 more: each reads a cell that is not computed here",
  );
  expect(line.match(/not computed here/gu)).toHaveLength(1);
  expect(line.length).toBeLessThan(900);

  const one = join(dirname(written("seed.txt", new Uint8Array())), "Scree one.xlsx");
  expect((await runAo(["new", one], NO_RENDERER)).exit).toBe(0);
  const few = ["A2: flax", "B2: 4", 'C2: =LOOKUP(2,1/EXACT($A$2:$A$2,"flax"),$B$2:$B$2)', "D2: =C2*2", "D3: =C2*3"];
  writeFileSync(join(`${one}.ao`, "sheets/Sheet1.md"), `# Sheet1\n${few.join("\n")}\n`);
  const second = await runAo(["save", one], NO_RENDERER);
  expect(second.text).toContain("Sheet1!D2, Sheet1!D3: it reads Sheet1!C2, which is not computed here");
});
