// A save whose sheet holds many formulas that cannot be written leaves them all out at once: it works the book out as
// often as it would for one, not once more for each. Each is refused by its own reason, and the rest is written.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

const passes = vi.hoisted(() => ({ made: 0 }));
vi.mock("./xlsx/engine.ts", async (original) => {
  const real = await original<typeof import("./xlsx/engine.ts")>();
  const openSheetTurn: typeof real.openSheetTurn = (...at) => {
    const t = real.openSheetTurn(...at);
    const apply: typeof t.s.apply = (...batch) => {
      passes.made++;
      return t.s.apply(...batch);
    };
    return { ...t, s: { ...t.s, apply } };
  };
  return { ...real, openSheetTurn };
});

beforeEach(() => {
  passes.made = 0;
});
afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** The save of `lines` under a book of twelve hives, their yards in B and their frames in C. */
async function saved(lines: readonly string[], format = ""): Promise<{ exit: number; text: string; sheet: string }> {
  const s = new XSheet("Hives");
  s.line(1, 1, [{ v: "Hive" }, { v: "Yard" }, { v: "Frames" }]);
  Array.from({ length: 12 }, (_, k) =>
    s.line(k + 2, 1, [{ v: `H-${k + 1}` }, { v: k % 2 === 0 ? "orchard" : "heath" }, { v: k + 4 }]),
  );
  const file = bookFile("Hives.xlsx", [s]);
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "sheets/Hives.md");
  writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${lines.join("\n")}\n`);
  if (format !== "") {
    const looks = join(`${file}.ao`, "format.md");
    writeFileSync(looks, `${readFileSync(looks, "utf8").trimEnd()}\n${format}\n`);
  }
  const r = await runAo(["save", file], NO_RENDERER);
  return { exit: r.exit, text: r.text, sheet: readFileSync(path, "utf8") };
}

it("many formulas refused for three reasons cost the save no more passes than three do", async () => {
  const rows = Array.from({ length: 12 }, (_, k) => k + 2);
  const bad = (r: number): string[] => [
    `F${r}: =COUNTIFS(B$2:B$13,B${r},">3",C$2:C$13)`,
    `G${r}: =SUMM(C${r}:C13)`,
    `H${r}: =Apiary!C${r}`,
  ];
  await saved([...bad(2), "I2: =C2*2"]);
  const few = passes.made;
  passes.made = 0;
  const r = await saved(rows.flatMap((n) => [...bad(n), `I${n}: =C${n}*2`]));
  expect(passes.made).toBeLessThanOrEqual(few);
  expect(r.exit).toBe(1);
  expect(r.text).toMatch(/changes? written, 36 not\./u);
  expect(r.text).toContain('gives COUNTIFS ">3" as its argument 3');
  expect(r.text).toContain("Excel has no function SUMM");
  expect(r.text).toContain("no sheet Apiary");
  expect(r.text.match(/\(11\): not written for the same reason/gu)).toHaveLength(3);
  for (const n of rows) for (const line of bad(n)) expect(r.sheet).toContain(`${line}\n`);
  expect(r.sheet).toMatch(/^I2:I13: =C2\*2/mu);
});

it("a formula that reads a table's header is written where the line that would change that header is refused", async () => {
  const r = await saved([`C1: ${"wax ".repeat(8_300)}`, "F2: =SUM(Combs[Frames])"], "## Hives\nA1:C13: table Combs");
  expect(r.exit).toBe(1);
  expect(r.text).toMatch(/changes? written, 1 not\./u);
  expect(r.sheet).toContain("=SUM(Combs[Frames]) → 114");
});
