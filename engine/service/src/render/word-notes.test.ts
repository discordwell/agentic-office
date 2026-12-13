// Page notes for blank space, on pages laid out by hand: a page left short because a kept table moved whole to the
// next names the choice, and a short paragraph under a table that ends one page, itself starting the next, is named
// as cut off from the table.
import { describe, expect, test } from "vitest";
import type { DrawnLine, DrawnPage } from "./facts.ts";
import { place } from "./place.ts";
import { wordNotes } from "./word-notes.ts";
import type { WordBlock, WordLayout } from "./word-types.ts";

/** US Letter in points with one-inch margins. */
const MARGINS = { top: 72, bottom: 72, left: 72, right: 72 };
const line = (text: string, top: number, order: number): DrawnLine => ({
  text,
  rect: { x0: 72, top, x1: 400, bottom: top + 14 },
  base: top + 11,
  order,
  size: 12,
  xs: new Float32Array(),
});
const page = (n: number, lines: readonly DrawnLine[]): DrawnPage => ({
  page: n,
  w: 612,
  h: 792,
  lines,
  objects: [],
  cut: [],
});
const block = (anchor: string, text: string, more: Partial<WordBlock> = {}): WordBlock => ({
  anchor,
  kind: "paragraph",
  text,
  cell: null,
  breaks: false,
  keep: false,
  before: 0,
  ...more,
});

function notes(pages: readonly DrawnPage[], blocks: readonly WordBlock[], repeatsHeader = false) {
  const layout: WordLayout = {
    blocks,
    tables: [{ anchor: "tbl001", repeatsHeader }],
    margins: MARGINS,
    running: [],
  };
  const body = pages.map((p) => p.lines);
  const placed = place(body, blocks);
  // The first block a page's legend lists: a cell's table, as the legend names a table that starts there.
  const first = (n: number) => {
    const b = blocks.find((x) => placed.located.get(x.anchor)?.page === n);
    const anchor = b?.cell?.table ?? b?.anchor;
    return anchor === undefined ? null : { anchor, breaks: false };
  };
  return wordNotes({ pages, body, placed, layout }, first);
}

const cell = (anchor: string, text: string, row: string, keep = false, header = false): WordBlock =>
  block(anchor, text, { cell: { table: "tbl001", row, header }, keep });

describe("a row split under a repeated header", () => {
  // Word split the memo's first row after its new column: half at the foot of page 2, half under the header page 3
  // repeats.
  test("names the body row, and not the header drawn again on the next page", () => {
    const p1 = [
      line("Option Main trade-off", 600, 0),
      line("Renew at Fenstock Lowest five-year cost, but no more space and", 690, 1),
    ];
    const p2 = [
      line("Option Main trade-off", 80, 2),
      line("no fix for the power supply", 100, 3),
      line("Move to Haverton Road Space to expand", 140, 4),
    ];
    const blocks = [
      block("tbl001", "", { kind: "table" }),
      cell("c00001", "Option", "r00001", false, true),
      cell("c00002", "Main trade-off", "r00001", false, true),
      cell("c00003", "Renew at Fenstock", "r00002"),
      cell(
        "c00004",
        "Lowest five-year cost, but no more space and no fix for the power supply",
        "r00002",
      ),
      cell("c00005", "Move to Haverton Road", "r00003"),
      cell("c00006", "Space to expand", "r00003"),
    ];
    const split = notes([page(1, p1), page(2, p2)], blocks, true).filter(
      (n) => n.kind === "row_split",
    );
    expect(split.map((n) => n.text)).toEqual([
      "page 1: the row {r00002} of the table {tbl001} is split, running on to page 2",
    ]);
  });
});

describe("page notes for blank space", () => {
  test("a page left 40% empty by a kept table that starts the next names the choice", () => {
    const text = [0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17].map(
      (k) => `Welcome to the pantry, paragraph ${k + 1} of the opening text.`,
    );
    const p1 = text.map((t, k) => line(t, 80 + k * 20, k));
    const shifts = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"].map(
      (d) => `Shift ${d} morning`,
    );
    const p2 = shifts.map((s, k) => line(s, 80 + k * 20, 100 + k));
    const blocks = [
      ...text.map((t, k) => block(`p${String(k).padStart(5, "0")}`, t)),
      block("tbl001", "", { kind: "table" }),
      ...shifts.map((s, k) => cell(`c0000${k + 1}`, s, `r0000${k + 1}`, k < shifts.length - 1)),
    ];
    const moved = notes([page(1, p1), page(2, p2)], blocks).filter((n) => n.kind === "moved_whole");
    expect(moved.map((n) => n.text.split(": ").slice(1).join(": "))).toEqual([
      "the table {tbl001}, which starts page 2, is kept on one page, and moved there whole; let it split with its header row repeated, shorten the text above, or move it",
    ]);
  });

  test("a short paragraph under a table that ends page 1 starts page 2: it is named, with the choice", () => {
    const p1 = [
      line("The shifts we run each week are these.", 80, 0),
      line("Shift Monday morning", 640, 1),
      line("Shift Tuesday evening", 680, 2),
    ];
    const p2 = [line("If you cannot make a shift, call the office.", 80, 3)];
    const blocks = [
      block("p00001", "The shifts we run each week are these."),
      block("tbl001", "", { kind: "table" }),
      cell("c00001", "Shift Monday morning", "r00001"),
      cell("c00002", "Shift Tuesday evening", "r00002"),
      block("p00002", "If you cannot make a shift, call the office."),
    ];
    const cut = notes([page(1, p1), page(2, p2)], blocks).filter(
      (n) => n.kind === "cut_from_table",
    );
    expect(cut.map((n) => n.text)).toEqual([
      'page 2: "If you cannot make a shift, call the office." {p00002}, right under the table {tbl001}, starts page 2 while the table ends page 1: keep the table\'s last row with the next paragraph, or put the text above the table',
    ]);
  });
});
