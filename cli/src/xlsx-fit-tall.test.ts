// A sheet fitted to a number of pages down is counted as it prints: at the whole percent at which its rows keep to
// those pages. A row of 15 points prints 14.25 of them, and a Letter page holds 684 points down at Excel's Normal
// margins, 504 turned. Where that is too small to read, the flag names the rows as the cause and the change that lets
// the sheet print larger.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** What a save says after it sets `words` on the line of a sheet of `rows` rows of two narrow columns. */
async function printed(rows: number, words: string): Promise<string[]> {
  const s = new XSheet("Coracles");
  s.line(1, 1, [{ v: "Hull" }, { v: "Span" }]);
  for (let r = 2; r <= rows; r++) s.line(r, 1, [{ v: `hull ${r}` }, { v: r }]);
  const file = written("Coracles.xlsx", writeXlsx({ title: "Coracles", sheets: [s], names: [], date1904: false }));
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const book = join(`${file}.ao`, "book.md");
  writeFileSync(book, readFileSync(book, "utf8").replace("1. Coracles", `1. Coracles · ${words}`));
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit, saved.text).toBe(0);
  return saved.text.split("\n");
}
const line = (text: readonly string[], start: string): string => text.find((l) => l.includes(start)) ?? "";

describe("a sheet fitted to pages down", () => {
  // 70 rows are 997.5 points: 684 / 997.5 is 68%. 200 rows on two pages are 100 a page: 684 / 1425 is 48%.
  it.each([
    [70, "one page wide · one page tall", "Coracles prints about 1 page wide and 1 tall at about 68% on Letter"],
    [70, "one page tall", "Coracles prints about 1 page wide and 1 tall at about 68% on Letter"],
    [200, "one page wide · 2 pages tall", "Coracles prints about 1 page wide and 2 tall at about 48% on Letter"],
    [30, "one page wide · one page tall", "Coracles prints about 1 page wide and 1 tall at about 100% on Letter"],
    // An A4 page holds 733.9 points down: 73%.
    [70, "A4 · one page wide · one page tall", "Coracles prints about 1 page wide and 1 tall at about 73% on A4"],
  ])("of %i rows, set %s, prints as said", async (rows, words, said) => {
    expect(line(await printed(rows, words), "Coracles prints about")).toContain(said);
  });

  it("is flagged with its rows as the cause where it prints too small to read", async () => {
    const flag = line(await printed(200, "one page wide · one page tall"), "⚑ Coracles");
    expect(flag).toContain("at about 24% of its size");
    expect(flag).toContain(
      "its 200 rows on one page down set its size; with ` · one page tall` taken off its line in book.md, it prints 5 pages tall at about 100%",
    );
    expect(flag).not.toContain("width");
  });

  it("is flagged with the page turned upright where that is enough", async () => {
    // 60 rows are 855 points: 504 / 855 is 58% turned, 684 / 855 is 80% upright.
    const flag = line(await printed(60, "one page wide · one page tall · landscape"), "⚑ Coracles");
    expect(flag).toContain("with ` · landscape` taken off its line in book.md, it prints at about 80%");
  });
});
