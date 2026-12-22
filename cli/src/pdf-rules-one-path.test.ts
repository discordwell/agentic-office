// A table whose rules are one path. A program that prints to PDF may draw every rule of a table as one filled path of
// thin bars, after the table's words: its box is the whole table's, but it covers none of the words, which are the
// page's text for ao open and in a Word file made from it. A box drawn over words still hides them.
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, removeCopies, written } from "./testing/files.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";

afterEach(removeCopies);

/** A bar's rectangle, its corner from the page's top left. */
const bar = (x: number, down: number, wide: number, high: number): string => `${x} ${792 - down - high} ${wide} ${high} re`;
const across = [100, 120, 140, 160].map((y) => bar(72, y, 300, 0.6));
const down = [72, 222, 372].map((x) => bar(x, 100, 0.6, 60.6));
const table = [
  words(72, 80, "What the shed holds this week, counted on Monday by the two of us."),
  ...[["Tool", "Number"], ["Rakes", "14"], ["Hoes", "9"]].flatMap(([a = "", b = ""], k) => [words(76, 114 + 20 * k, a), words(226, 114 + 20 * k, b)]),
];

describe("a table's rules drawn as one path after its words", () => {
  it("cover none of them, in the page's text and in a Word file made from it", async () => {
    const pdf = written("shed.pdf", drawnPdf([[...table, `0 g ${[...across, ...down].join(" ")} f`]]));
    const opened = await runAo(["open", pdf], { PATH: "" });
    expect(opened.exit, opened.text).toBe(0);
    expect(opened.text).not.toContain("covered");
    const page = readFileSync(`${pdf}.ao/pages/01.md`, "utf8");
    for (const w of ["Rakes", "14", "Hoes", "9"]) expect(page).toContain(w);
    const docx = pdf.replace(/pdf$/u, "docx");
    const made = await runAo(["new", docx, "--from", pdf], { PATH: "" });
    expect(made.exit, made.text).toBe(0);
    const body = bodyLines(docx).join("\n");
    for (const w of ["Rakes", "14", "Hoes", "9"]) expect(body).toContain(w);
  }, 120_000);

  it("while one box over words hides them, also where a second box stands inside it", async () => {
    const [box, inner] = [bar(70, 124, 304, 36), bar(80, 128, 20, 8)];
    for (const path of [box, `${box} ${inner}`]) {
      const pdf = written("shed.pdf", drawnPdf([[...table, `0.8 g ${path} f`]]));
      const opened = await runAo(["open", pdf], { PATH: "" });
      expect(opened.text).toContain("covered");
    }
  }, 120_000);
});
