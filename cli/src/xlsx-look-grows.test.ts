// A look line new in format.md, in a save whose sheet file inserts rows or columns, names the rows and columns as the
// folder laid them out and grows with the lines inserted inside its range, so a block's every row keeps the look. Only
// a range that can name no line the folder shows, wholly inside the inserted lines by their new numbers or wholly past
// the sheet's last row, names lines as the save leaves the sheet. Each result is read from the saved file's styles.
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

/** Sheet "Quern": a grist a row with its sheaves and husk in rows 2 to 6, then a tally of the sheaves in row 7. */
function quern(): XSheet {
  const s = new XSheet("Quern");
  s.line(1, 1, ["Grist", "Sheaves", "Husk"].map((v) => ({ v })));
  const rows: [string, number, string][] = [
    ["Teff", 3, "fine"],
    ["Emmer", 2, "coarse"],
    ["Fonio", 4, "fine"],
    ["Durum", 5, "coarse"],
    ["Kamut", 1, "fine"],
  ];
  rows.forEach(([grist, n, husk], k) => s.line(k + 2, 1, [{ v: grist }, { v: n }, { v: husk }]));
  s.line(7, 1, [{ v: "Tally" }, { f: "SUM(B2:B6)", v: 15 }]);
  return s;
}

interface Edit {
  /** Lines put right under the line of each row named, as laid out. */
  readonly under?: Readonly<Record<number, readonly string[]>>;
  /** Rows whose lines are removed, which deletes them. */
  readonly gone?: readonly number[];
  /** Lines added at the end of the sheet's file. */
  readonly end?: readonly string[];
  /** Look lines added under ## Quern in format.md. */
  readonly looks: readonly string[];
}

/** The workbook opened, its folder edited, saved: the receipt. */
async function saved(edit: Edit): Promise<{ file: string; receipt: string }> {
  const file = bookFile("Quern.xlsx", [quern()]);
  await runAo(["open", file], NO_RENDERER);
  const sheet = join(`${file}.ao`, "sheets/Quern.md");
  const lines = readFileSync(sheet, "utf8").trimEnd().split("\n");
  const row = (l: string): number => Number(/^(\d+) \| /u.exec(l)?.[1] ?? 0);
  expect(lines.filter((l) => row(l) > 0)).toHaveLength(7);
  const out = lines.flatMap((l) =>
    edit.gone?.includes(row(l)) === true ? [] : [l, ...(edit.under?.[row(l)] ?? [])],
  );
  writeFileSync(sheet, `${[...out, ...(edit.end ?? [])].join("\n")}\n`);
  const format = join(`${file}.ao`, "format.md");
  writeFileSync(format, `${readFileSync(format, "utf8").trimEnd()}\n${edit.looks.join("\n")}\n`);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(0);
  return { file, receipt: r.text };
}

/**
 * Each row of the saved sheet, its first cell's text, then `word` when every one of its first `cols` cells has that
 * look in the file's styles, nothing when none has, else each cell's: "2 Teff italic", "9 Tally".
 */
function looks(file: string, word: "italic" | "bold", cols = 3): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const { model } = m;
  const s = model.sheets[0];
  const last = s?.used?.bottom ?? 0;
  return Array.from({ length: last }, (_, k) => k + 1).flatMap((row) => {
    const name = s?.cells.get(row, 1)?.cached;
    const has = Array.from({ length: cols }, (_, k) => {
      const c = s?.cells.get(row, k + 1);
      const font = c === undefined ? undefined : model.styles.classOf(c.xf)?.font;
      return word === "italic" ? font?.italic === true : font?.bold === true;
    });
    const each = has.map((h) => (h ? word : "-"));
    const shown = has.every(Boolean) ? [word] : has.some(Boolean) ? each : [];
    return [[row, name?.kind === "text" ? name.s : "", ...shown].join(" ").trimEnd()];
  });
}

/** Each row from 1, a grist a word in `names`, rows `first` to `last` with the look, the rest without it. */
const rowsWith = (names: string, first: number, last: number, word: string): string[] =>
  names
    .split(" ")
    .map((n, k) => (k + 1 >= first && k + 1 <= last ? `${k + 1} ${n} ${word}` : `${k + 1} ${n}`));

const TWO_IN = "Grist Teff Emmer Quinoa Sorghum Fonio Durum Kamut Tally";
const [QUINOA, SORGHUM] = ["+ | Quinoa | 2 | coarse", "+ | Sorghum | 1 | fine"];
const TWO_PLUS = [QUINOA, SORGHUM];
const BLOCK = ["A2:C6: italic"];

describe("a look line over rows a save inserts inside its range", () => {
  it("gives every row of the block the look, the inserted `+ |` rows among them", async () => {
    const { file, receipt } = await saved({ under: { 3: TWO_PLUS }, looks: BLOCK });
    expect(looks(file, "italic")).toEqual(rowsWith(TWO_IN, 2, 8, "italic"));
    expect(receipt).toContain("format.md line 7: italic, on A2:C8 as the file now numbers it");
  });

  it("does so for the rows an insert line adds", async () => {
    const lines = ["insert 2 rows after 3", "A4: Quinoa", "B4: 2", "C4: coarse"];
    const { file } = await saved({
      under: { 3: [...lines, "A5: Sorghum", "B5: 1", "C5: fine"] },
      looks: BLOCK,
    });
    expect(looks(file, "italic")).toEqual(rowsWith(TWO_IN, 2, 8, "italic"));
  });

  it("does so for two inserts inside the block", async () => {
    const { file } = await saved({ under: { 3: [QUINOA], 5: [SORGHUM] }, looks: BLOCK });
    const names = "Grist Teff Emmer Quinoa Fonio Durum Sorghum Kamut Tally";
    expect(looks(file, "italic")).toEqual(rowsWith(names, 2, 8, "italic"));
  });

  it("does so beside a row of the block the same save deletes", async () => {
    const { file } = await saved({ under: { 3: TWO_PLUS }, gone: [5], looks: BLOCK });
    const names = "Grist Teff Emmer Quinoa Sorghum Fonio Kamut Tally";
    expect(looks(file, "italic")).toEqual(rowsWith(names, 2, 7, "italic"));
  });

  it("gives the look to the columns a save inserts inside its range", async () => {
    const { file, receipt } = await saved({ end: ["insert 1 column after B"], looks: BLOCK });
    const names = "Grist Teff Emmer Fonio Durum Kamut Tally";
    expect(looks(file, "italic", 4)).toEqual(rowsWith(names, 2, 6, "italic"));
    expect(receipt).toContain("italic, on A2:D6 as the file now numbers it");
  });
});

describe("a look line over a block an insert only touches", () => {
  it("reaches the row put in right above it, under the header, which takes the look of the data below", async () => {
    const { file } = await saved({ under: { 1: [QUINOA] }, looks: BLOCK });
    const names = "Grist Quinoa Teff Emmer Fonio Durum Kamut Tally";
    expect(looks(file, "italic")).toEqual(rowsWith(names, 2, 7, "italic"));
  });

  it("reaches the row put in right under it, which takes the look of the row above", async () => {
    const { file } = await saved({ under: { 6: [SORGHUM] }, looks: BLOCK });
    const names = "Grist Teff Emmer Fonio Durum Kamut Sorghum Tally";
    expect(looks(file, "italic")).toEqual(rowsWith(names, 2, 7, "italic"));
  });
});

describe("a look line that can name no row the folder shows", () => {
  it("lands on the row an insert line adds, wholly inside its range", async () => {
    const { file, receipt } = await saved({
      under: { 3: ["insert 1 row after 3", "A4: Quinoa", "B4: 2"] },
      looks: ["A4:C4: bold"],
    });
    const names = "Grist Teff Emmer Quinoa Fonio Durum Kamut Tally";
    expect(looks(file, "bold")).toEqual(rowsWith(names, 4, 4, "bold"));
    expect(receipt).toContain("format.md line 7: bold, on A4:C4, the inserted row");
  });

  it("names a row past the sheet's last one by its number once the rows are in", async () => {
    const { file, receipt } = await saved({ under: { 3: TWO_PLUS }, looks: ["A9:C9: bold"] });
    expect(looks(file, "bold")).toEqual(rowsWith(TWO_IN, 9, 9, "bold"));
    expect(receipt).toContain("bold, on A9:C9 as the file now numbers it");
  });

  it("names a new row as its cells in the sheet file do, under a deleted row", async () => {
    const { file, receipt } = await saved({
      under: { 4: ["insert 1 row after 4", "A5: Quinoa", "B5: 2"] },
      gone: [2],
      looks: ["A5:C5: bold"],
    });
    const names = "Grist Emmer Fonio Quinoa Durum Kamut Tally";
    expect(looks(file, "bold")).toEqual(rowsWith(names, 4, 4, "bold"));
    expect(receipt).toContain("bold, on A4:C4 as the file now numbers it, the inserted row");
  });

  it("names a new row as its cells in the sheet file do, under a row inserted above", async () => {
    const { file } = await saved({
      under: {
        1: ["insert 1 row after 1", "A2: Sorghum", "B2: 1"],
        4: ["insert 1 row after 4", "A5: Quinoa"],
      },
      looks: ["A5:C5: bold"],
    });
    const names = "Grist Sorghum Teff Emmer Fonio Quinoa Durum Kamut Tally";
    expect(looks(file, "bold")).toEqual(rowsWith(names, 6, 6, "bold"));
  });

  it("names a row the same save's own lines write past the last one as they name it", async () => {
    const { file } = await saved({
      under: { 3: TWO_PLUS },
      end: ["A9: Hoard", "B9: 6"],
      looks: ["A9:C9: bold"],
    });
    expect(looks(file, "bold")).toEqual([...rowsWith(TWO_IN, 0, 0, "bold"), "10", "11 Hoard bold"]);
  });
});
