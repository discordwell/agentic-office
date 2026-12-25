// ao check on the empty sheet that openpyxl makes with a workbook and a script leaves before its own.
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

/** Workbook "Hives.xlsx" of these sheets: one with words where there are some, else one with nothing. */
const book = (...sheets: readonly (readonly [name: string, words?: string])[]): string =>
  bookFile("Hives.xlsx", sheets.map(([name, words]) => {
    const s = new XSheet(name);
    if (words !== undefined) s.line(1, 1, [{ v: words }]);
    return s;
  }));
const check = async (now: string, ...old: string[]): Promise<string[]> =>
  (await runAo(["check", now, ...old.flatMap((o) => ["--against", o])], { PATH: "" })).text.split("\n").filter((l) => l.startsWith("- "));

const OPENS = '- sheet "Sheet": holds nothing, and the workbook opens on it. Take it out (openpyxl, which makes it with every new workbook: `wb.remove(wb["Sheet"])`).';

it("names an empty sheet that nobody named and the workbook opens on", async () => {
  const now = book(["Sheet"], ["Frames", "Eleven frames"]);
  expect(await check(now)).toEqual([OPENS]);
  expect(await check(now, book(["Frames", "Eleven frames"]))).toEqual([OPENS]);
});

it("says nothing of one behind the others, one with a name of its own, one that stood there, or a workbook with nothing at all", async () => {
  expect(await check(book(["Frames", "Eleven frames"], ["Sheet2"]))).toEqual([]);
  expect(await check(book(["For notes"], ["Frames", "Eleven frames"]))).toEqual([]);
  expect(await check(book(["Sheet"]))).toEqual([]);
  expect(await check(book(["Sheet"], ["Frames", "Twelve frames"]), book(["Sheet"], ["Frames", "Eleven frames"]))).toEqual([]);
});
