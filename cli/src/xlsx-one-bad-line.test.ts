// One line a save cannot write costs only itself: the cells, notes and charts typed beside it are written, and the
// receipt gives its reason for that line alone. A character no file can hold is stored as Excel stores one. Each
// result is read from the saved file or from the folder laid out from it.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheets "Dovecote", four lofts with their nests and pairs, and "Feed". */
function dovecote(): XSheet[] {
  const s = new XSheet("Dovecote");
  s.line(1, 1, [{ v: "loft" }, { v: "nests" }, { v: "pairs" }]);
  ["east", "west", "north", "south"].forEach((loft, k) => s.line(2 + k, 1, [{ v: loft }, { v: 12 + k }, { v: 5 + k }]));
  const f = new XSheet("Feed");
  f.line(1, 1, [{ v: "grain" }, { v: "sacks" }]);
  f.line(2, 1, [{ v: "tares" }, { v: 3 }]);
  return [s, f];
}

interface Saved {
  readonly exit: number;
  readonly receipt: string;
  /** What a cell of Dovecote stores. */
  readonly cell: (row: number, col: number) => unknown;
  /** The folder's files as the save laid them out, or as it kept them. */
  readonly text: (path: string) => string;
}

/** The book opened, lines put at the end of the files named, and saved. */
async function saved(lines: Readonly<Record<string, readonly string[]>>): Promise<Saved> {
  const file = bookFile("Dovecote.xlsx", dovecote());
  await runAo(["open", file], NO_RENDERER);
  const text = (path: string): string => readFileSync(join(`${file}.ao`, path), "utf8");
  for (const [path, more] of Object.entries(lines))
    writeFileSync(join(`${file}.ao`, path), `${text(path).replace("(no charts)\n", "").trimEnd()}\n${more.join("\n")}\n`);
  const r = await runAo(["save", file], NO_RENDERER);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const cell = (row: number, col: number): unknown => {
    const i = m.model.sheets[0]?.cells.get(row, col)?.input;
    return i?.kind === "text" ? i.s : i?.kind === "number" ? i.n : null;
  };
  return { exit: r.exit, receipt: r.text, cell, text };
}

/** The receipt's lines under "Not written, to fix:". */
const notWritten = (receipt: string): string[] =>
  (/Not written, to fix:\n((?:- .*\n?)*)/u.exec(receipt)?.[1] ?? "").split("\n").filter((l) => l.startsWith("- "));

const CELLS = "sheets/Dovecote.md";

describe("a line that cannot be written", () => {
  it.each([
    ["past the last column", "XFE3: 7", '"XFE3" is no address'],
    ["past the last row", "E1048577: 7", '"E1048577" is no address'],
  ])("as its cell is %s leaves the cells beside it written", async (_, bad, why) => {
    const r = await saved({ [CELLS]: ["E2: 31", bad, "E4: cote", "E5: =SUM(B2:B5)"] });
    expect([r.cell(2, 5), r.cell(4, 5)]).toEqual([31, "cote"]);
    expect(r.text(CELLS)).toContain("=SUM(B2:B5) → 54");
    expect([r.exit, notWritten(r.receipt)]).toEqual([1, [expect.stringContaining(why)]]);
  });

  it("as its note is on no cell of the sheet leaves the notes beside it written", async () => {
    const r = await saved({ [CELLS]: ["  note on A3: draughty", "  note on XFE4: here", "  note on A5: limewashed"] });
    expect(r.text(CELLS)).toMatch(/note on A3[^\n]*: draughty[^]*note on A5[^\n]*: limewashed/u);
    expect([r.exit, notWritten(r.receipt)]).toEqual([1, [expect.stringContaining('"XFE4" is no address')]]);
  });

  it.each([
    ["draws a sheet the book lacks", "at H20:M32 · categories A2:A5 · series Pigeons!B2:B5", "no sheet Pigeons"],
    ["stands off the sheet", "at XFE20:XFK32 · categories A2:A5 · series C2:C5", '"XFE20:XFK32" is no address'],
  ])("as its chart %s leaves the chart beside it drawn", async (_, bad, why) => {
    const good = 'chart: column "Nests" · at H2:M16 · categories A2:A5 · series B2:B5 named B1';
    const r = await saved({ "charts.md": ["## Dovecote", good, `chart: column "Pairs" · ${bad}`] });
    expect(r.text("charts.md")).toContain('chart 1: column "Nests"');
    expect([r.exit, notWritten(r.receipt)]).toEqual([1, [expect.stringContaining(why)]]);
  });
});

it("stores a character no file holds as Excel does, in a cell and in a note, and writes what is beside it", async () => {
  const r = await saved({ [CELLS]: ["E2: 31", "E3: ring\ufffe4", "E4: cote", "  note on A3: be\u0007ll", "  note on A5: limewashed"] });
  expect([r.exit, r.cell(2, 5), r.cell(3, 5), r.cell(4, 5)]).toEqual([0, 31, "ring\ufffe4", "cote"]);
  expect(r.text(CELLS)).toMatch(/note on A3[^\n]*: be\u0007ll[^]*note on A5[^\n]*: limewashed/u);
});
