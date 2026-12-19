// A new piece's line written with facts its add takes none of: the save that makes the piece writes them too, and a
// line of it the save cannot write stays the piece's own, under its anchor, so no later save makes the piece again
// or writes the line as another piece's words. A new table's alt text goes with it, with a box or without.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A new deck with one slide after its cover, of these lines (a "Title Only" slide by default), saved: slide 2. */
async function deckWith(title: string, lines = '# slide · layout "Title Only"'): Promise<string> {
  const file = written("Kelp rafts.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), `${lines}\ntitle: ${title}\n`);
  await ao("save", file);
  return file;
}

/** Slide n's file with `lines` right after the first line that holds `words`. */
function addedAfter(file: string, n: number, words: string, lines: readonly string[]): void {
  const path = slidePath(file, n);
  const now = readFileSync(path, "utf8").split("\n");
  const k = now.findIndex((l) => l.includes(words));
  writeFileSync(path, [...now.slice(0, k + 1), ...lines, ...now.slice(k + 1)].join("\n"));
}

/** The lines of the block a piece's line heads in slide n's file: that line and the lines under it. */
function blockOf(file: string, n: number, head: RegExp): string[] {
  const lines = readFileSync(slidePath(file, n), "utf8").split("\n");
  const k = lines.findIndex((l) => head.test(l));
  const end = lines.findIndex((l, i) => i > k && !l.startsWith(" "));
  return k < 0 ? [] : lines.slice(k, end < 0 ? undefined : end);
}

const linesWith = (file: string, n: number, words: string): string[] =>
  readFileSync(slidePath(file, n), "utf8")
    .split("\n")
    .filter((l) => l.includes(words));

const head = (text: string): string => text.split("\n")[0] ?? "";

describe("a new text box with a text size on its line", () => {
  it("is made once, at that size, by the save that makes it", async () => {
    const file = await deckWith("Rafts at Lowmere");
    const words = "Every raft is roped by Friday.";
    pieceAdded(file, 2, `text box · x 0.80 y 5.10 w 11.50 h 0.80 · text 22 pt: ${words}`);
    const first = await ao("save", file);
    const second = await ao("save", file);
    const third = await ao("save", file);
    const lines = linesWith(file, 2, words);
    expect({
      first: head(first.text),
      notWritten: first.text.includes("Not written"),
      second: head(second.text),
      third: head(third.text),
      boxes: lines.length,
      size: lines.map((l) => / · text 22 pt\b/u.test(l)),
    }).toEqual({
      first: "Saved Kelp rafts.pptx: 2 changes written.",
      notWritten: false,
      second: expect.stringMatching(/^Nothing to save\b/u),
      third: expect.stringMatching(/^Nothing to save\b/u),
      boxes: 1,
      size: [true],
    });
  });

  it("whose size the save cannot read is made once, its line then that box's own", async () => {
    const file = await deckWith("Rafts at Lowmere");
    const words = "Nets go out at dawn.";
    pieceAdded(file, 2, `text box · x 0.80 y 5.10 w 11.50 h 0.80 · text 22 px: ${words}`);
    const first = await ao("save", file);
    const kept = linesWith(file, 2, words);
    const second = await ao("save", file);
    expect({
      first: head(first.text),
      kept: kept.map((l) => /^\{[a-z0-9]+\} text box · .* · text 22 px: /u.test(l)),
      second: head(second.text),
      boxes: linesWith(file, 2, words).length,
    }).toEqual({
      first: "Saved Kelp rafts.pptx: 1 change written, 1 not.",
      kept: [true],
      second: "Not saved: no line of the folder was written to Kelp rafts.pptx by this save; it keeps what the folder's earlier saves wrote.",
      boxes: 1,
    });
  });
});

const CHART = [
  "chart column",
  "  categories: Lowmere · Spratt · Cleave",
  '  series "2034": 14 · 22 · 9 · colour accent3',
  '  series "2035": 17 · 19 · 12 · colour accent5',
];

describe("a new chart written under a slide's title", () => {
  it("takes its series' colours in the save that makes it, and leaves the title its words", async () => {
    const file = await deckWith("Nets by quay");
    addedAfter(file, 2, "Nets by quay", CHART);
    const first = await ao("save", file);
    const second = await ao("save", file);
    expect({
      notWritten: first.text.includes("Not written"),
      second: head(second.text),
      title: blockOf(file, 2, /^\{[a-z0-9]+\} title /u).slice(1),
      series: blockOf(file, 2, /^\{[a-z0-9]+\} chart, /u).filter((l) => l.startsWith("  series ")),
    }).toEqual({
      notWritten: false,
      second: expect.stringMatching(/^Nothing to save\b/u),
      title: [expect.stringMatching(/^ {2}\{[a-z0-9]+\} Nets by quay$/u)],
      series: [
        '  series "2034": 14 · 22 · 9 · colour accent3',
        '  series "2035": 17 · 19 · 12 · colour accent5',
      ],
    });
  });

  it("keeps a line it cannot write under the chart, in place of the chart's own, never under the title", async () => {
    const file = await deckWith("Nets by quay");
    const lines = [...CHART, "  category axis title: Slipway"];
    lines[2] = '  series "2034": 14 · 22 · 9 · colour reddish';
    addedAfter(file, 2, "Nets by quay", lines);
    const first = await ao("save", file);
    const chart = blockOf(file, 2, /^\{[a-z0-9]+\} chart, /u);
    const second = await ao("save", file);
    expect({
      first: head(first.text),
      series: chart.filter((l) => l.startsWith("  series ")),
      axis: chart.filter((l) => l.includes("axis title")),
      second: second.text.includes("Nets by quay"),
      title: blockOf(file, 2, /^\{[a-z0-9]+\} title /u).slice(1),
    }).toEqual({
      first: "Saved Kelp rafts.pptx: 2 changes written, 2 not.",
      series: [
        '  series "2034": 14 · 22 · 9 · colour reddish',
        '  series "2035": 17 · 19 · 12 · colour accent5',
      ],
      axis: ["  category axis title: Slipway"],
      second: false,
      title: [expect.stringMatching(/^ {2}\{[a-z0-9]+\} Nets by quay$/u)],
    });
  });
});

it("writes a new table's alt text with the table when it takes the place of the slide's content", async () => {
  const file = await deckWith(
    "Crabpot count",
    '# slide · layout "Title and Content"\ncontent:\n  Counted at dawn',
  );
  const path = slidePath(file, 2);
  const now = readFileSync(path, "utf8").split("\n");
  const k = now.findIndex((l) => / content · /u.test(l));
  const table = ["table", "  | Slipway | Pots |", "  | Lowmere | 40 |", "  alt: Pots by slipway"];
  writeFileSync(path, [...now.slice(0, k), ...table, ...now.slice(k + 2)].join("\n"));
  const saved = await ao("save", file);
  expect({
    notWritten: saved.text.includes("Not written"),
    alt: blockOf(file, 2, /^\{[a-z0-9]+\} table /u).filter((l) => l.includes("alt:")),
    content: linesWith(file, 2, " content · ").length,
  }).toEqual({ notWritten: false, alt: ["  alt: Pots by slipway"], content: 0 });
});
