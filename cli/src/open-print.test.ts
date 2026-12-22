// What a call that opens files prints, one file or several: under the length a harness shows whole, each file's guide
// before any file's text, a guide of one kind once, and where to read what did not fit.
import { existsSync, readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { aoCommand } from "./going.ts";
import { limitOf } from "./limit.ts";
import { PRINTED } from "./open-print.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies, written } from "./testing/files.ts";
import { textPdf } from "./testing/page-files.ts";
import { contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";
import { wordFile } from "./testing/word.ts";
import type { Said } from "./verbs.ts";

afterEach(removeCopies);

const paragraph = (text: string, style = ""): string =>
  `<w:p>${style === "" ? "" : `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>`}<w:r><w:t>${text}</w:t></w:r></w:p>`;
const times = (n: number): number[] => Array.from({ length: n }, (_, k) => k + 1);

/** `n` short paragraphs, so that line numbers and anchors take more room than the words. */
const list = (name: string, n: number): string =>
  wordFile(name, times(n).map((k) => paragraph(`Row ${k} of the tiles by the kiln door`)).join(""));
/** About 11,000 characters, no two parts alike. */
const temperatures = (k: number): string =>
  times(900).map((m) => `At ${m} it held ${(m * m * 31 + k * 977) % 1300}.`).join(" ").slice(0, 11_000);
/** A heading and a long paragraph, `n` times: a body of many files. */
const book = (name: string, n: number): string =>
  wordFile(
    name,
    times(n)
      .map((k) => paragraph(`Part ${k} of the kiln log`, "Heading1") + paragraph(temperatures(k)))
      .join(""),
  );
const talk = (name: string, n: number): string =>
  written(name, smallDeck("Kiln", times(n).map((k) => ({ layout: "Title and Content", pieces: [titleOf(`Glaze ${k} ${"held its colour in the winter firing, ".repeat(3)}and cooled`), contentOf([`Tile ${k}`])] }))));
const shelves = (name: string, sheets: number, rows: number): string =>
  bookFile(
    name,
    times(sheets).map((k) => {
      const s = new XSheet(`Shelf ${k}`);
      for (const r of times(rows)) s.line(r, 1, [{ v: `Tile ${r}` }, { v: r * k }]);
      return s;
    }),
  );
const letters = (name: string, pages: number): string =>
  written(name, textPdf(times(pages).map((k) => ({ lines: [`Page ${k} of the kiln log, on the glaze of that day`] }))));

const opened = (...args: string[]): Promise<Said> => aoCommand(["open", ...args], {}, limitOf({}));
const guideOf = (file: string): string => readFileSync(`${file}.ao/README.md`, "utf8").trimEnd();
/** The place each line of what did not fit names, as the file and the line number it gives. */
const rests = (text: string): { file: string; line: number }[] =>
  [...text.matchAll(/^The rest did not fit in this answer: read on in (.+?\.md)(?: from line (\d+))?\.$/gmu)].map((m) => ({
    file: m[1] ?? "",
    line: Number(m[2] ?? 1),
  }));

describe("one long file", () => {
  it.each([
    ["a Word file of many short lines", () => list("Rows.docx", 240)],
    ["a Word file of many parts", () => book("Log.docx", 400)],
    ["a deck of many slides", () => talk("Kiln.pptx", 120)],
    ["a workbook of many sheets", () => shelves("Shelves.xlsx", 220, 4)],
    ["a PDF of many pages", () => letters("Log.pdf", 900)],
  ])("%s prints under the bound, its guide first, and names where to read on", async (_, make) => {
    const file = make();
    for (const args of [[file], [file, "--guide", "full"], [file, "--fresh"]]) {
      const { text, exit } = await opened(...args);
      expect(exit).toBe(0);
      expect(text.length).toBeLessThanOrEqual(PRINTED);
      expect(text).toContain(guideOf(file).split("\n").slice(0, 12).join("\n"));
      const [rest] = rests(text);
      if (rest === undefined) continue;
      expect(existsSync(rest.file)).toBe(true);
      expect(readFileSync(rest.file, "utf8").split("\n").length).toBeGreaterThanOrEqual(rest.line);
    }
  }, 120_000);

  it("is printed whole where it fits", async () => {
    const { text } = await opened(list("Rows.docx", 40));
    expect(rests(text)).toEqual([]);
    expect(text).toContain("Row 40 of");
  });
});

describe("several files", () => {
  it("share one answer: every guide before any text, and of each file as much as its share holds", async () => {
    const files = [talk("Kiln.pptx", 60), shelves("Shelves.xlsx", 12, 40), list("Rows.docx", 12)];
    const { text, exit } = await opened(...files);
    expect(exit).toBe(0);
    expect(text.length).toBeLessThanOrEqual(PRINTED);
    const guides = files.map((f) => text.indexOf(guideOf(f)));
    expect(Math.min(...guides)).toBeGreaterThan(0);
    const texts = files.map((f) => text.indexOf(`\nFrom ${f}.ao/:\n`));
    expect(Math.min(...texts)).toBeGreaterThan(Math.max(...guides));
    // The short file is whole: what it leaves of its share goes to the others.
    expect(text).toContain("Row 12 of");
    expect(text).toContain("deck.md:");
    expect(text).toContain("book.md:");
  });

  it("of one kind print its guide once, and of the second's the lines that differ", async () => {
    const [first, second] = [list("Rows.docx", 6), book("Log.docx", 2)];
    const { text } = await opened(first, second);
    expect(text.split("A line is a paragraph, heading, list item or table row after its {anchor}")).toHaveLength(2);
    expect(text).toContain("Its guide, README.md, is that of Rows.docx above, but for the lines that follow.");
    for (const line of guideOf(second).split("\n")) expect(text).toContain(line);
  });

  it("are each read on at the first line the answer does not hold", async () => {
    const files = times(3).map((k) => list(`Rows ${k}.docx`, 240));
    const { text } = await opened(...files);
    expect(rests(text).map((r) => r.file)).toEqual(files.map((f) => `${f}.ao/body.md`));
    for (const { file, line } of rests(text)) {
      const lines = readFileSync(file, "utf8").split("\n");
      expect(text).toContain(`\t${lines[line - 2] ?? "?"}\n`);
      expect(text).not.toContain(lines[line - 1] ?? "");
    }
  });

  it("are opened where one of them is not there, which is named first", async () => {
    const file = list("Rows.docx", 3);
    const { text, exit } = await opened(`${file}.none.docx`, file);
    expect(exit).toBe(2);
    expect(text).toMatch(/^ao: no file .+\.none\.docx\n\n/u);
    expect(text).toContain("Row 3 of");
  });

  it("take the call's switches, before or after their names", async () => {
    const files = [list("Rows.docx", 3), list("Rows.docx", 3)];
    const { text } = await opened("--track", files[0] ?? "", files[1] ?? "", "--author", "Odhran Kitto");
    expect(text).toMatch(/^Tracked changes on\b.*"Odhran Kitto"/mu);
    for (const f of files) expect(readFileSync(`${f}.ao/README.md`, "utf8")).toContain("Odhran Kitto");
  });

  it("are all laid out where there are more than the answer has room for, and it says how many", async () => {
    const files = times(60).map((k) => list(`Rows ${k}.docx`, 2));
    const { text } = await opened(...files);
    expect(text.length).toBeLessThanOrEqual(PRINTED);
    expect(text).toMatch(/\n\d+ more files are laid out, each in its own folder beside it/u);
    for (const f of files) expect(existsSync(`${f}.ao/README.md`)).toBe(true);
  }, 60_000);
});
