// The look judges a table's break by the rule the save keeps it by (keptWhole): a short table is kept on one page, a
// longer one may break with its last two rows together. So one table gets one answer across the two saves the look's
// notes lead to: split as the save left it, then kept whole and moved to the next page. On pages laid out by hand.
import { describe, expect, test } from "vitest";
import type { DrawnLine, DrawnPage } from "./facts.ts";
import { place } from "./place.ts";
import { wordNotes } from "./word-notes.ts";
import type { WordBlock } from "./word-types.ts";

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

const TEXT = Array.from(
  { length: 19 },
  (_, k) => `The orchard opens at dawn, note ${k + 1} of the gate rules.`,
);
const rowText = (k: number): string => (k === 0 ? "Plot Keeper" : `Plot ${k} Keeper ${k}`);

/**
 * The notes on a table of `rows` rows after the text: `whole`, kept on one page and moved to page 2, the text ending
 * page 1 a little past half way; else split as the save's rule leaves it, its last two rows on page 2.
 */
function notesOn(rows: number, whole: boolean): string[] {
  const text = TEXT.map((t, k) => line(t, 80 + k * 20, k));
  const drawn = Array.from({ length: rows }, (_, k) => rowText(k));
  const p1 = whole
    ? text
    : [...text, ...drawn.slice(0, -2).map((t, k) => line(t, 600 + k * 20, 50 + k))];
  const p2 = (whole ? drawn : drawn.slice(-2)).map((t, k) => line(t, 80 + k * 20, 100 + k));
  const blocks = [
    ...TEXT.map((t, k) => block(`p${String(k).padStart(5, "0")}`, t)),
    block("tbl001", "", { kind: "table" }),
    ...drawn.map((t, k) =>
      block(`c${String(k).padStart(5, "0")}`, t, {
        cell: { table: "tbl001", row: `r${String(k).padStart(5, "0")}`, header: false },
        keep: whole ? k < rows - 1 : k === rows - 2,
      }),
    ),
  ];
  const pages = [page(1, p1), page(2, p2)];
  const body = pages.map((p) => p.lines);
  const placed = place(body, blocks);
  const first = (n: number) => {
    const b = blocks.find((x) => placed.located.get(x.anchor)?.page === n);
    const anchor = b?.cell?.table ?? b?.anchor;
    return anchor === undefined ? null : { anchor, breaks: false };
  };
  const layout = {
    blocks,
    tables: [{ anchor: "tbl001", repeatsHeader: false }],
    margins: MARGINS,
    running: [],
  };
  return wordNotes({ pages, body, placed, layout }, first)
    .filter((n) => n.kind === "table_split" || n.kind === "moved_whole")
    .map((n) => n.kind);
}

describe("a table's break, as the look judges it", () => {
  test("a table of six rows may break: split is no fault, and kept whole and moved it is asked to split", () => {
    expect({ split: notesOn(6, false), whole: notesOn(6, true) }).toEqual({
      split: [],
      whole: ["moved_whole"],
    });
  });

  test("a table of four rows is kept whole: split is a fault, and kept whole and moved it is not asked to split", () => {
    expect({ split: notesOn(4, false), whole: notesOn(4, true) }).toEqual({
      split: ["table_split"],
      whole: [],
    });
  });
});
