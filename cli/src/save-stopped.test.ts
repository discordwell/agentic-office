// A save that a fault ends, ao's own or the machine's, answers in one line: the lines it was writing, that the file is
// as it was and the folder keeps its edits, and the error, never the error's stack. What the line advises then writes
// the rest.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, expect, it, vi } from "vitest";
import { runAo } from "./cli.ts";
import { endedText } from "./going.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

/** A workbook's turn that has a fault of its own where a write holds the words "Peg 7". */
vi.mock("./xlsx/engine.ts", async (real) => {
  const m = await real<typeof import("./xlsx/engine.ts")>();
  return {
    ...m,
    openSheetTurn: (...args: Parameters<typeof m.openSheetTurn>) => {
      const t = m.openSheetTurn(...args);
      const apply = t.s.apply.bind(t.s);
      t.s.apply = (...given: Parameters<typeof apply>) => {
        if (JSON.stringify(given).includes("Peg 7")) throw new RangeError("a fault\nin two lines");
        return apply(...given);
      };
      return t;
    },
  };
});

afterEach(removeCopies);

const ENV = { PATH: "" };

async function pegs(): Promise<string> {
  const s = new XSheet("Pegs");
  s.line(1, 1, [{ v: "Peg" }, { v: "Length" }]);
  for (const [k, length] of [40, 55, 60].entries()) s.line(k + 2, 1, [{ v: `Peg ${k + 1}` }, { v: length }]);
  const file = bookFile("Pegs.xlsx", [s]);
  expect((await runAo(["open", file], ENV)).exit).toBe(0);
  return file;
}
const sheet = (file: string): string => join(`${file}.ao`, "sheets/Pegs.md");
const lines = (file: string): string[] => readFileSync(sheet(file), "utf8").trimEnd().split("\n");
function add(file: string, ...more: readonly string[]): void {
  writeFileSync(sheet(file), `${[...lines(file), ...more].join("\n")}\n`);
}
const stopped = async (file: string): Promise<string> =>
  runAo(["save", file], ENV).then(
    (said) => `ended ${said.exit}: ${said.text}`,
    (error: unknown) => (error instanceof Error ? error.message : String(error)),
  );

it("a save that a fault of its own ends names the lines it was writing in one sentence, writes nothing, and saves the others once those are out", async () => {
  const file = await pegs();
  const was = readFileSync(file);
  add(file, "A5: Peg 7", "B5: 70");
  const mine = lines(file);
  expect(await stopped(file)).toMatch(
    new RegExp(`^The save of Pegs\\.xlsx stopped on an error while it wrote sheets/Pegs\\.md lines ${mine.length - 1} and ${mine.length}, so nothing is written: Pegs\\.xlsx is as it was, .* The error: RangeError: a fault in two lines$`, "u"),
  );
  expect([readFileSync(file).equals(was), lines(file)]).toEqual([true, mine]);
  writeFileSync(sheet(file), `${[...mine.slice(0, -2), "A5: Peg 8"].join("\n")}\n`);
  expect((await runAo(["save", file], ENV)).exit).toBe(0);
});

it("a workbook's save whose process ended is said to have run out of memory where its log says so, and to have written the file where it did", () => {
  const log = "FATAL ERROR: Ineffective mark-compacts near heap limit Allocation failed - JavaScript heap out of memory\n";
  expect([endedText("Pegs.xlsx", false, log), endedText("Pegs.xlsx", false, ""), endedText("Pegs.xlsx", true, log)]).toEqual([
    expect.stringMatching(/ran out of memory before it wrote anything: the file is as it was/u),
    expect.stringMatching(/was ended before it wrote anything: the file is as it was/u),
    expect.stringMatching(/was ended after it wrote the file/u),
  ]);
});
