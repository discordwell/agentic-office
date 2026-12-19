// A slide's table replaced by a chart written on the lines it held: a series line may name its colour before the `: `,
// as a piece line's facts go, and where the chart is not written the table is not deleted either.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A new deck whose slide 2 holds a table of pots by slipway, saved. */
async function deckWithTable(): Promise<string> {
  const file = written("Kelp rafts.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [
      '# slide · layout "Title Only"',
      "title: Pots by slipway",
      "table · x 0.60 y 1.80 w 8.00 h 1.60",
      "  | Slipway | 2034 | 2035 |",
      "  | Lowmere | 10 | 12 |",
      "  | Spratt | 20 | 18 |",
      "  | Cleave | 30 | 33 |",
      "",
    ].join("\n"),
  );
  await ao("save", file);
  return file;
}

/** Slide 2's table block replaced by these lines. */
function tableReplaced(file: string, lines: readonly string[]): void {
  const path = slidePath(file, 2);
  const now = readFileSync(path, "utf8").split("\n");
  const k = now.findIndex((l) => /^\{[a-z0-9]+\} table /u.test(l));
  let end = k + 1;
  while (end < now.length && now[end]?.startsWith("  ")) end++;
  writeFileSync(path, [...now.slice(0, k), ...lines, ...now.slice(end)].join("\n"));
}

const tableLines = (file: string): string[] =>
  readFileSync(slidePath(file, 2), "utf8")
    .split("\n")
    .filter((l) => / table 4 × 3 · /u.test(l));

describe("a chart written in place of a slide's table", () => {
  it("takes a series line that names its colour before the `: `", async () => {
    const file = await deckWithTable();
    tableReplaced(file, [
      "chart column · x 0.60 y 1.80 w 8.00 h 4.00",
      "  categories: Lowmere · Spratt · Cleave",
      '  series "2034" · colour accent3: 10 · 20 · 30',
      '  series "2035" · colour accent5: 12 · 18 · 33',
    ]);
    const saved = await ao("save", file);
    const series = readFileSync(slidePath(file, 2), "utf8")
      .split("\n")
      .filter((l) => l.startsWith("  series "));
    expect({
      refused: saved.text.includes("Not written"),
      table: tableLines(file),
      series,
    }).toEqual({
      refused: false,
      table: [],
      series: [
        '  series "2034": 10 · 20 · 30 · colour accent3',
        '  series "2035": 12 · 18 · 33 · colour accent5',
      ],
    });
  });

  it("not written, leaves the table it replaces undeleted, and says so", async () => {
    const file = await deckWithTable();
    tableReplaced(file, [
      "chart column · x 0.60 y 1.80 w 8.00 h 4.00",
      '  series "2034": 10 · 20 · 30',
    ]);
    const saved = await ao("save", file);
    expect({
      head: saved.text.split("\n")[0],
      deleted: /\bdeleted$/mu.test(saved.text),
      said: /: not written: \{[a-z0-9]+\} table 4 × 3, deleted, is not deleted either, since the chart column written in its place is not written: it is back$/mu.test(
        saved.text,
      ),
      table: tableLines(file).length,
    }).toEqual({
      head: "Not saved: no line of the folder was written to Kelp rafts.pptx by this save; it keeps what the folder's earlier save wrote.",
      deleted: false,
      said: true,
      table: 1,
    });
  });
});
