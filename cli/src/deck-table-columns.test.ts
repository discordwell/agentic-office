// Cells added at the same places in every row of a slide's table are that many new columns, each at its place, in one
// save; cells deleted from the same columns of every row delete those columns, as one cell more or fewer does one.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A new deck whose slide 2 holds a table of these rows, saved. */
async function deckWithRows(rows: readonly string[]): Promise<string> {
  const file = written("Kelp rafts.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [
      '# slide · layout "Title Only"',
      "title: Creels by slipway",
      "table · x 0.60 y 1.80 w 10.00 h 1.60",
      ...rows.map((r) => `  | ${r} |`),
      "",
    ].join("\n"),
  );
  await ao("save", file);
  return file;
}

const ROW = /^ {2}\| (.*) \|$/u;
const ANCHOR = /^\{[a-z0-9]+\} /u;

/** Slide 2's table rows, each cell's words without its anchor. */
const rowsOf = (file: string): string[][] =>
  readFileSync(slidePath(file, 2), "utf8")
    .split("\n")
    .flatMap((l) => {
      const m = ROW.exec(l);
      return m === null ? [] : [(m[1] ?? "").split(" | ").map((c) => c.replace(ANCHOR, ""))];
    });

/** Slide 2's table rows rewritten by `f`, each given its cells as the file writes them, anchors and all. */
function rowsRewritten(file: string, f: (cells: string[], row: number) => string[]): void {
  const path = slidePath(file, 2);
  let row = 0;
  const out = readFileSync(path, "utf8")
    .split("\n")
    .map((l) => {
      const m = ROW.exec(l);
      return m === null ? l : `  | ${f((m[1] ?? "").split(" | "), row++).join(" | ")} |`;
    });
  writeFileSync(path, out.join("\n"));
}

describe("a slide's table", () => {
  it("takes three new columns in one save, one between two of its own and two after them", async () => {
    const file = await deckWithRows(["Slipway | Creels", "Lowmere | 40", "Spratt | 25"]);
    const floats = ["Floats", "12", "9"];
    const oars = ["Oars", "6", "4"];
    const cleats = ["Cleats", "30", "18"];
    rowsRewritten(file, (cells, r) => [
      cells[0] ?? "",
      floats[r] ?? "",
      cells[1] ?? "",
      oars[r] ?? "",
      cleats[r] ?? "",
    ]);
    const saved = await ao("save", file);
    expect({
      head: saved.text.split("\n")[0],
      refused: saved.text.includes("Not written"),
      rows: rowsOf(file),
    }).toEqual({
      head: "Saved Kelp rafts.pptx: 3 changes written.",
      refused: false,
      rows: [
        ["Slipway", "Floats", "Creels", "Oars", "Cleats"],
        ["Lowmere", "12", "40", "6", "30"],
        ["Spratt", "9", "25", "4", "18"],
      ],
    });
  });

  it("loses two columns in one save when their cells are deleted from every row", async () => {
    const file = await deckWithRows([
      "Slipway | Floats | Creels | Oars",
      "Lowmere | 12 | 40 | 6",
      "Spratt | 9 | 25 | 4",
    ]);
    rowsRewritten(file, (cells) => [cells[0] ?? "", cells[2] ?? ""]);
    const saved = await ao("save", file);
    expect({
      head: saved.text.split("\n")[0],
      rows: rowsOf(file),
    }).toEqual({
      head: "Saved Kelp rafts.pptx: 2 changes written.",
      rows: [
        ["Slipway", "Creels"],
        ["Lowmere", "40"],
        ["Spratt", "25"],
      ],
    });
  });
});
