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
