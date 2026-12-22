// A table's rows typed as Markdown or as they read, with the line of dashes under the header or with no bar at their
// ends, in a Word file's text and on a slide: the save makes them the table's rows, and says once which it read so. Two lines alike may
// be words that hold a |, so they stay words, and the save says how a row is typed.
import { readFileSync, readdirSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { flowOf } from "./testing/flow.ts";
import { newFile } from "./testing/new-file.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

/** The saved Word file's paragraphs and tables, a table as [cells / rows]. */
const flow = (file: string): string[] => flowOf(mainXml(file)).filter((s) => s !== "");

async function word(...lines: string[]) {
  const file = await newFile("Tarring.docx", ["Tarring by the quarter", ...lines]);
  return { file, ...(await runAo(["save", file], {})) };
}

describe("in a Word file", () => {
  it("the line of dashes under a header is no row and no paragraph", async () => {
    const { file, exit, text } = await word("| Boat | Tar | Cost |", "|---|:---:|---:|", "| Coble | 3 | 15 |", "| Punt | 4 | 18 |", "Paid in spring.");
    expect(exit, text).toBe(0);
    expect(flow(file)).toEqual(["Tarring by the quarter", "[Boat | Tar | Cost / Coble | 3 | 15 / Punt | 4 | 18]", "Paid in spring."]);
    expect(mainXml(file).match(/<w:jc w:val="center"\/>/gu)).toHaveLength(3);
    expect(text).not.toContain("typed with no bar");
  });

  it("rows with no bar at their ends are a table's, with a line of dashes or three alike", async () => {
    const dashed = await word("Boat | Tar", "--- | ---", "Coble | 3");
    expect(dashed.exit, dashed.text).toBe(0);
    expect(flow(dashed.file)).toEqual(["Tarring by the quarter", "[Boat | Tar / Coble | 3]"]);
    const three = await word("Boat | Tar | Cost", "Coble | 3 | 15", "Punt | 4 | 18");
    expect(three.exit, three.text).toBe(0);
    expect(flow(three.file)).toEqual(["Tarring by the quarter", "[Boat | Tar | Cost / Coble | 3 | 15 / Punt | 4 | 18]"]);
    expect(three.text.match(/read as a table's rows/gu)).toHaveLength(1);
    expect(three.text).toContain("lines 2 to 4, typed with no bar at an end");
  });

  it("rows typed bare under a row with its bars and a line of dashes are the table's, each column as the colons say", async () => {
    const { file, exit, text } = await word("| Boat | Tar |", "|---|:---:|", "Coble | 3", "Punt | 4");
    expect(exit, text).toBe(0);
    expect(flow(file)).toEqual(["Tarring by the quarter", "[Boat | Tar / Coble | 3 / Punt | 4]"]);
    expect(mainXml(file).match(/<w:jc w:val="center"\/>/gu)).toHaveLength(3);
  });

  it("a row typed bare under a standing table is its next row", async () => {
    const { file } = await word("| Boat | Tar | Cost |", "| Coble | 3 | 15 |", "Paid in spring.");
    for (const row of ["Punt | 4 | 18", "Dory | 2 | 11 |", "| Skiff | 5 | 20"]) {
      editBody(file, (ls) => {
        const last = ls.findLastIndex((l) => /^\{\w+\} \| /u.test(l));
        return [...ls.slice(0, last + 1), row, ...ls.slice(last + 1)];
      });
      const out = await runAo(["save", file], {});
      expect(out.exit, out.text).toBe(0);
    }
    expect(flow(file)).toEqual([
      "Tarring by the quarter",
      "[Boat | Tar | Cost / Coble | 3 | 15 / Punt | 4 | 18 / Dory | 2 | 11 / Skiff | 5 | 20]",
      "Paid in spring.",
    ]);
  });

  it("two lines alike stay words, which the save says", async () => {
    const { file, exit, text } = await word("12 Thole Row | Fenmouth", "0113 496 0000 | boats@example.com", "Open all year.");
    expect(exit, text).toBe(0);
    expect(flow(file)).toEqual(["Tarring by the quarter", "12 Thole Row | Fenmouth", "0113 496 0000 | boats@example.com", "Open all year."]);
    expect(text).toContain("lines 2 to 3 stand as words with | in them");
  });

  it("one line of words with a bar, and lines of other lengths, stay as they are without a word", async () => {
    const { file, exit, text } = await word("Fenmouth | Boat office", "Open all year.", "- Tar | pitch", "- Rope | twine", "- Oars | sails");
    expect(exit, text).toBe(0);
    expect(flow(file)).toContain("Fenmouth | Boat office");
    expect(text).not.toMatch(/table's rows|stand as words/u);
  });
});

/** The rows of the saved deck's table on slide n, as its folder shows them, the anchors aside. */
const rows = (file: string, n: number): string[] =>
  readFileSync(slidePath(file, n), "utf8")
    .split("\n")
    .filter((l) => l.startsWith("  | "))
    .map((l) => l.trim().replace(/\{\w+\} /gu, ""));

async function deck(...lines: string[]) {
  const file = written("Tarring.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(`${file}.ao`, "slides", "01a.md"), ['# slide · layout "Title and Content"', "title: Tarring by the quarter", ...lines, ""].join("\n"));
  const out = await ao("save", file);
  expect(readdirSync(join(`${file}.ao`, "slides"))).toHaveLength(2);
  return { file, ...out };
}
const TABLE = ["| Boat | Tar | Cost |", "| Coble | 3 | 15 |", "| Punt | 4 | 18 |"];

describe("on a slide", () => {
  it("the line of dashes under a header is no row", async () => {
    for (const under of [["| Boat | Tar | Cost |", "|---|---|---|", ...TABLE.slice(1)], ["content: table", "  | Boat | Tar | Cost |", "  | :-- | --: | --- |", "  | Coble | 3 | 15 |", "  | Punt | 4 | 18 |"]]) {
      const { file, exit, text } = await deck(...under);
      expect(exit, text).toBe(0);
      expect(rows(file, 2)).toEqual(TABLE);
      expect(text).toContain("of dashes left out");
    }
  });

  it("a row of two dashes a cell, which says there is nothing there, stays", async () => {
    const { file, exit, text } = await deck(TABLE[0] ?? "", "| -- | -- | -- |", TABLE[1] ?? "");
    expect(exit, text).toBe(0);
    expect(rows(file, 2)).toEqual([TABLE[0], "| -- | -- | -- |", TABLE[1]]);
  });

  it("rows with no bar at their ends are a table's, three alike or under a table's line", async () => {
    const three = await deck("Boat | Tar | Cost", "Coble | 3 | 15", "Punt | 4 | 18");
    expect(three.exit, three.text).toBe(0);
    expect(rows(three.file, 2)).toEqual(TABLE);
    const under = await deck("content: table", "  Boat | Tar | Cost", "  Coble | 3 | 15");
    expect(under.exit, under.text).toBe(0);
    expect(rows(under.file, 2)).toEqual(TABLE.slice(0, 2));
    expect(under.text).toContain("lines 4 to 5, typed with no bar at an end, read as a table's rows");
  });

  it("a row typed bare among a standing table's is one of its rows, and those after it stay", async () => {
    const { file } = await deck(...TABLE);
    const path = slidePath(file, 2);
    const ls = readFileSync(path, "utf8").split("\n");
    const at = ls.findIndex((l) => l.includes("Coble"));
    writeFileSync(path, [...ls.slice(0, at + 1), "Wherry | 6 | 24", ...ls.slice(at + 1)].join("\n"));
    const out = await ao("save", file);
    expect(out.exit, out.text).toBe(0);
    expect(rows(file, 2)).toEqual([...TABLE.slice(0, 2), "| Wherry | 6 | 24 |", TABLE[2]]);
  });

  it("two lines alike stay words, which the save says", async () => {
    const { file, exit, text } = await deck("Upper jetty | 4 berths", "Lower jetty | 6 berths");
    expect(exit, text).toBe(0);
    expect(rows(file, 2)).toEqual([]);
    expect(readFileSync(slidePath(file, 2), "utf8")).toContain("Upper jetty | 4 berths");
    expect(text).toContain("lines 3 to 4 stand as words with | in them");
  });
});
