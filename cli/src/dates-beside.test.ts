// A date that another file of the Claude Code session gives is no date with no source: the receipt of a deck's, a
// workbook's and a PDF form's save names none of them, whether that file's folder is open or closed, and still names a
// date no file gives.
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { edit } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

let data = "";
beforeEach(() => {
  data = mkdtempSync(join(tmpdir(), "ao-dates-beside-"));
});
afterEach(() => {
  rmSync(data, { recursive: true, force: true });
  removeCopies();
});

const HEAD = "Dates this save wrote that the file gives nowhere, each to check against the request:";
const ao = (...args: string[]): Promise<{ exit: number; text: string }> =>
  runAo(args, { PATH: "", CLAUDE_CODE_SESSION_ID: "dates-beside", AO_DATA: data });

/** The dates under the receipt's heading. */
async function named(file: string): Promise<string[]> {
  const lines = (await ao("save", file)).text.split("\n");
  const from = lines.indexOf(HEAD);
  return from < 0 ? [] : lines.slice(from + 1, from + 2).flatMap((l) => /"([^"]+)"/u.exec(l)?.[1] ?? []);
}

/** The list a deck is made from: sailings with their days, as Excel holds days. */
const sailings = (): string => {
  const s = new XSheet("Sailings");
  s.line(1, 1, [{ v: "Ship" }, { v: "First day" }]);
  s.line(2, 1, [{ v: "Marigold" }, { v: 48_290, s: { numFmt: "yyyy-mm-dd" } }]);
  return bookFile("Sailings.xlsx", [s]);
};
const deck = (): string =>
  written(
    "Winter.pptx",
    smallDeck("Winter", [{ layout: "Title Only", pieces: [titleOf("Winter sailings"), boxOf("First", 2, "First day to come")] }]),
  );
const first = (file: string, words: string): void =>
  edit(file, 1, /First day/u, (l) => l.replace(/First day.*$/u, words));

describe("a date another file of the session gives", () => {
  it("is not named by a deck's save, the workbook open or closed, where one no file gives is", async () => {
    const [list, file] = [sailings(), deck()];
    for (const f of [list, file]) await ao("open", f);
    first(file, "First day: 17 March 2032");
    const open = await named(file);
    await ao("close", list);
    first(file, "First day: 17 March 2032, then 4 May 2032");
    expect({ open, closed: await named(file) }).toEqual({ open: [], closed: ["4 May 2032"] });
  });

  it("is not named by a workbook's save where a closed deck gives it", async () => {
    const [list, file] = [sailings(), deck()];
    for (const f of [list, file]) await ao("open", f);
    first(file, "First day: 9 October 2031");
    await ao("save", file);
    await ao("close", file);
    const sheet = join(`${list}.ao`, "sheets/Sailings.md");
    writeFileSync(sheet, `${readFileSync(sheet, "utf8").trimEnd()}\nD1: Lay-up from 9 October 2031 to 2 November 2031\n`);
    expect(await named(list)).toEqual(["2 November 2031"]);
  });
});
