// A wide sheet prints readably. A save that writes a sheet printing more than one page across, with no column
// repeated at the left of the pages after the first, names it with the one fix: one page wide, at the scale that
// comes to, where its type stays readable, else its key column (the columns frozen at its left, else A) repeated.
// book.md's `prints column A at the left of each page` repeats a column as Excel's Print_Titles name does, and a
// repeated column takes its width from every page after the first.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { writeXlsx, XSheet, type XName } from "@agentic-office/bench/generator/xlsx";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const BOOK = "/xl/workbook.xml" as PartName;

/**
 * Sheet "Weighings": a key column A 10 wide (60 points in print), then eleven columns 14 wide (84 points), frozen below
 * row 1 and right of column A, over 20 rows. A Letter page in portrait holds 511.2 points across at Excel's Normal
 * margins: A:F (480 points) on page 1, G:L (504) on page 2.
 */
function trials(): XSheet {
  const s = new XSheet("Weighings");
  s.cols.push({ min: 1, max: 1, width: 10 }, { min: 2, max: 12, width: 14 });
  s.line(1, 1, [{ v: "Tray" }, ...Array.from({ length: 11 }, (_, k) => ({ v: `Tally ${k + 1}` }))]);
  for (let r = 2; r <= 21; r++)
    s.line(r, 1, [
      { v: `Tray ${r - 1}` },
      ...Array.from({ length: 11 }, (_, k) => ({ v: r * 10 + k })),
    ]);
  s.freeze = { rows: 1, cols: 1 };
  return s;
}

const bookFile = (names: readonly XName[] = []): string =>
  written(
    "Weighings.xlsx",
    writeXlsx({ title: "Weighings", sheets: [trials()], names, date1904: false }),
  );

const at = (file: string, path: string): string => join(`${file}.ao`, path);

function titlesOf(file: string): string | null {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error("the workbook does not open");
  const xml = partXml(opened.doc, BOOK);
  const text = xml?.ok === true ? xml.xml.text : "";
  return /<definedName name="_xlnm\.Print_Titles"[^>]*>([^<]*)</u.exec(text)?.[1] ?? null;
}

describe("a sheet the save wrote that prints more than one page across", () => {
  it("is named with the one fix: one page wide at its readable scale, not a choice", async () => {
    const file = bookFile();
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    const sheet = at(file, "sheets/Weighings.md");
    writeFileSync(sheet, `${readFileSync(sheet, "utf8").trimEnd()}\nA23: Checked\n`);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    const line = saved.text.split("\n").find((l) => l.includes("only the first shows")) ?? "";
    expect(line).toMatch(
      /Weighings prints its rows across 2 pages, and only the first shows column A/u,
    );
    expect(line).toMatch(
      /if the person wants it on paper, ` · one page wide( · landscape)?` on its line in book\.md prints it one page across at about \d+%/u,
    );
    expect(line).not.toMatch(/` · prints column A at the left of each page` repeats column A/u);
  });

  it("repeats the column book.md names at the left of each page, which every later page makes room for", async () => {
    const file = bookFile();
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    const book = at(file, "book.md");
    writeFileSync(
      book,
      readFileSync(book, "utf8").replace(
        /^1\. Weighings(.*)$/mu,
        "1. Weighings$1 · prints column A at the left of each page",
      ),
    );
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(titlesOf(file)).toBe("Weighings!$A:$A");
    expect(saved.text).not.toMatch(/only the first shows/u);
    // Page 2 holds 511.2 less column A's 60 points: G:K (420), and L goes to page 3.
    expect(saved.text).toMatch(
      /columns A:F \| G:K \| L; column A repeats at the left of each page/u,
    );
    expect(readFileSync(book, "utf8")).toMatch(
      /^1\. Weighings .*prints column A at the left of each page/mu,
    );
  });
});

it("a save names the columns of each page as Excel for Windows prints them too, where its narrower columns end a page at another", async () => {
  // 85 characters of width: 510 of the 511.2 points of a page, and 446 at Excel for Windows' seven pixels a digit.
  const s = new XSheet("Costs");
  for (const [k, width] of [12, 40, 14, 11, 8, 6, 28].entries()) s.cols.push({ min: k + 1, max: k + 1, width });
  s.line(1, 1, ["Day", "What", "Who", "Paid", "Net", "Tax", "Remark"].map((v) => ({ v })));
  for (let r = 2; r <= 9; r++) s.line(r, 1, [10, 20, 30, 40, 50, 60, 70].map((v) => ({ v })));
  const file = written("Costs.xlsx", writeXlsx({ title: "Costs", sheets: [s], names: [], date1904: false }));
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const lines = at(file, "book.md");
  writeFileSync(lines, readFileSync(lines, "utf8").replace(/^1\. Costs(.*)$/mu, "1. Costs$1 · prints column A at the left of each page"));
  const { text } = await runAo(["save", file], NO_RENDERER);
  expect(text).toMatch(/columns A:E \| F:G; column A repeats at the left of each page; in Excel for Windows columns A:F \| G/u);
});

describe("a sheet whose print titles are a column and a row, as Excel writes them", () => {
  it("shows both in book.md, and keeps the column when only the row is taken off", async () => {
    const file = bookFile([
      { name: "_xlnm.Print_Titles", formula: "Weighings!$A:$A,Weighings!$1:$1", local: 0 },
    ]);
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    const book = at(file, "book.md");
    const line = /^1\. Weighings.*$/mu.exec(readFileSync(book, "utf8"))?.[0] ?? "";
    expect(line).toMatch(/prints row 1 atop each page/u);
    expect(line).toMatch(/prints column A at the left of each page/u);
    writeFileSync(book, readFileSync(book, "utf8").replace(" · prints row 1 atop each page", ""));
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
    expect(titlesOf(file)).toBe("Weighings!$A:$A");
  });
});
