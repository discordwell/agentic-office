// A PDF whose letters are each placed on their own, as a browser prints a page: the words of a page of short lines, of
// a heading whose letters are set apart and of a line under a slanting word are read whole, in the page's text, in a
// Word file made from it and in the words a note quotes; and words with a narrow gap and no blank drawn between them stay
// words of their own. The pages are drawn by hand on Letter paper, 612 pt by 792.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterAll, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, inAny, turned, widthInAny } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { wordFactsOf } from "./testing/pdf-word.ts";

afterAll(removeCopies);
const MS = 120_000;

/** A line whose every letter and blank is placed on its own, `apart` points further on than the font moves. */
function placed(x: number, down: number, text: string, size = 11, apart = 0): string {
  let at = x;
  return [...text]
    .map((c) => {
      const op = inAny(Number(at.toFixed(2)), down, c, size);
      at += widthInAny(c, size) + apart;
      return op;
    })
    .join("\n");
}

/** Words with no blank drawn between them, each `gap` points after the last. */
function apartBy(x: number, down: number, gap: number, words: readonly string[]): string {
  let at = x;
  return words
    .map((w) => {
      const op = placed(at, down, w);
      at += widthInAny(w) + gap;
      return op;
    })
    .join("\n");
}

async function opened(ops: readonly string[]): Promise<{ readonly file: string; readonly lines: string[] }> {
  const file = written("printed.pdf", drawnPdf([ops]));
  const open = await runAo(["open", file], { PATH: "" });
  expect(open.exit, open.text).toBe(0);
  const page = readFileSync(join(`${file}.ao`, "pages", "01.md"), "utf8").split("\n").slice(1);
  return { file, lines: page.filter((l) => l.trim() !== "") };
}

const GOODS = ["Ladder", "Fence post", "Kettle", "Barrow", "Gate hook", "Bucket", "Apple tree", "Seed tray"];
const price = (k: number): string => `${(k * 7 + 3) % 40}.${k % 2 === 0 ? "50" : "25"}`;
/** A name at the left and a price at the right, line under line, as a price list or a table of contents stands. */
const list = (from: number, count: number): string[] =>
  Array.from({ length: count }, (_, k) => {
    const down = from + 14 * k;
    return `${placed(45, down, GOODS[k % GOODS.length] ?? "")}\n${placed(520, down, price(k))}`;
  });

it("reads the names and prices of a list whole where each letter is placed on its own", async () => {
  const { file, lines } = await opened([placed(45, 60, "Price list", 22), ...list(100, 24)]);
  const words = lines.join(" ").split(/[\s|·]+/u);
  for (const name of GOODS.flatMap((g) => g.split(" "))) expect(words.filter((w) => w === name), name).toHaveLength(3);
  expect(lines[0]).toBe("# Price list");
  expect(words).toContain("38.25");
  expect(words.filter((w) => /^[A-Za-z]$/u.test(w))).toEqual([]);

  const docx = file.replace(/\.pdf$/u, ".docx");
  const made = await runAo(["new", docx, "--from", file], { PATH: "" });
  expect(made.exit, made.text).toBe(0);
  const inFile = wordFactsOf(docx).paragraphs.flatMap((p) => p.text.split(/\s+/u));
  expect(inFile.filter((w) => w === "Kettle")).toHaveLength(3);
  expect(inFile.filter((w) => /^[A-Za-z]$/u.test(w))).toEqual([]);
}, MS);

it("reads a line whole under a word set aslant across the page", async () => {
  const slanting = [..."HELD"].map((c, k) => turned(350 + 45 * k, 290 - 45 * k, 45, c, "B 70"));
  const { lines } = await opened([
    `0.8 g ${slanting.join(" ")} 0 g`,
    placed(45, 78, "Due on receipt: 1,250.00 euros"),
  ]);
  expect(lines).toContain("Due on receipt: 1,250.00 euros");
}, MS);

it("reads a heading whose letters are set apart as its words, over a list and over running text", async () => {
  const running = Array.from({ length: 12 }, (_, k) =>
    placed(45, 120 + 14 * k, "The gate stands open from April to October and the keys are kept by the warden."),
  );
  for (const under of [list(120, 12), running]) {
    const { lines } = await opened([placed(45, 60, "GARDEN TOOLS", 18, 2.7), placed(45, 84, "for hire by the day", 11, 3.3), ...under]);
    expect(lines.join("\n")).toMatch(/GARDEN TOOLS/u);
    expect(lines.join("\n")).toMatch(/for hire by the day/u);
  }
}, MS);

it("keeps words apart that a narrow gap parts with no blank drawn, short ones too", async () => {
  const { lines } = await opened([
    apartBy(45, 60, 2, ["Room", "12", "of", "40"]),
    apartBy(45, 90, 2, ["1", "to", "n"]),
    apartBy(45, 120, 2, ["an", "i", "as", "a", "j"]),
    ...list(160, 12),
  ]);
  const text = lines.join("\n");
  for (const line of ["Room 12 of 40", "1 to n", "an i as a j"]) expect(text).toContain(line);
}, MS);
