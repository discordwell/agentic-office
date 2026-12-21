// A save that changes an input of a formula whose stored value the engine worked out otherwise when the file opened,
// as a file written by a program that works no formula out holds them: the formula takes the engine's value, as every
// formula a save works out does, the cells that read it take theirs, the receipt names the formula with the value the
// file stored, and Excel is asked to work the workbook out when it opens it. A viewer that does not calculate then
// shows a value in each.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "./xlsx/layout.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Larder": jars by crate, each crate's weight twice its jars, and the weights' total; C3 stored as 999. */
function larder(): XSheet {
  const s = new XSheet("Larder");
  s.line(1, 1, [{ v: "Crate" }, { v: "Jars" }, { v: "Weight" }]);
  s.line(2, 1, [{ v: "Medlar" }, { v: 12 }, { f: "B2*2", v: 24 }]);
  s.line(3, 1, [{ v: "Sloe" }, { v: 7 }, { f: "B3*2", v: 999 }]);
  s.line(4, 1, [{ v: "Bullace" }, { v: 5 }, { f: "B4*2", v: 10 }]);
  s.line(6, 1, [{ v: "Total" }, null, { f: "SUM(C2:C4)", v: 48 }]);
  return s;
}

/** The stored value of each formula cell of column C in the saved file, null where the file stores none. */
function stored(file: string): Record<string, number | null> {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return Object.fromEntries(
    [2, 3, 4, 6].map((row) => {
      const c = s?.cells.get(row, 3);
      return [`C${row}`, c?.cached?.kind === "number" ? c.cached.n : null];
    }),
  );
}

/** Whether the saved file asks Excel to work every formula out when it opens it. */
function asksForCalc(file: string): boolean {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  return m.model.calc.fullCalcOnLoad;
}

describe("a save that reaches a formula whose stored value the engine worked out otherwise at open", () => {
  it("stores the engine's value in it and in the cells that read it, names it, and asks Excel to work the file out", async () => {
    const file = bookFile("Larder.xlsx", [larder()]);
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    const path = join(`${file}.ao`, "sheets", "Larder.md");
    const was = readFileSync(path, "utf8");
    const now = was.replace(/^(\S*3 \| Sloe \| )7\b/mu, "$19");
    expect(now).not.toBe(was);
    writeFileSync(path, now);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(stored(file)).toEqual({ C2: 24, C3: 18, C4: 10, C6: 52 });
    expect(saved.text).not.toMatch(/no stored value/u);
    expect(saved.text).toMatch(
      /1 formula cell holds ao's own working, where the file's stored value and the engine's differed when the file opened: Larder!C3 \(it stored 999\)\. Excel works it out again when it opens the file\./u,
    );
    expect(asksForCalc(file)).toBe(true);
  });
});
