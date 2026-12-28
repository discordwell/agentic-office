// A sheet's row heights, on one line of format.md, `heights: 1 30 · 5:8 22`, those set by hand, which a save sets, changes
// and takes off; and its hidden rows and columns, which a save hides and shows again by their `#` line in the sheet's file,
// by `hide column C` typed there, or by `C:C: hidden` in format.md.
import { appendFileSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const path = (file: string, name: "format" | "sheet"): string =>
  join(`${file}.ao`, name === "format" ? "format.md" : "sheets/Creels.md");
const read = (file: string, name: "format" | "sheet"): string => readFileSync(path(file, name), "utf8");
const save = async (file: string): Promise<{ exit: number; text: string }> => runAo(["save", file], NO_RENDERER);

/** Six rows of creels with a remark that wraps in D3. */
async function creels(): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Creels.xlsx");
  await runAo(["new", file], NO_RENDERER);
  writeFileSync(join(`${file}.ao`, "book.md"), "1. Creels\n");
  const rows = ["1 | Creel | Landed | Tar | Remark", "2 | Whelk | 4 | 2.5 | dry", "3 | Winkle | 6 | 3 | the rope was cut and tied again at the second thwart, so look at it before it goes out", "4 | Dunlin | 2 | 1 | dry", "5 | Plover | 7 | 4 | dry", "6 | Knot | 3 | 2 | dry"];
  writeFileSync(path(file, "sheet"), `${rows.join("\n")}\n`);
  appendFileSync(path(file, "format"), "\n## Creels\nwidths: D 20\nD3: wrap\n");
  const s = await save(file);
  expect(s.exit, s.text).toBe(0);
  return file;
}

function sheetOf(file: string) {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets.find((x) => x.name === "Creels");
  if (s === undefined) throw new Error("no sheet Creels");
  return s;
}
/** Each row's height set by hand, by its number. */
const byHand = (file: string): Record<number, number | null> => {
  const s = sheetOf(file);
  return Object.fromEntries([...s.heightsByHand].map((row) => [row, s.rows.get(row)?.size ?? null]));
};
const hidden = (file: string): { rows: number[]; cols: number[] } => {
  const s = sheetOf(file);
  const of = (lines: ReadonlyMap<number, { readonly hidden: boolean }>): number[] =>
    [...lines].flatMap(([n, p]) => (p.hidden ? [n] : [])).toSorted((a, b) => a - b);
  return { rows: of(s.rows), cols: of(s.cols) };
};

function edit(file: string, name: "format" | "sheet", from: string | RegExp, to: string): void {
  const text = read(file, name);
  expect(text).toMatch(from);
  writeFileSync(path(file, name), text.replace(from, () => to));
}

describe("a row's height", () => {
  it("is set by its line in format.md, an empty row's too, and shows there", async () => {
    const file = await creels();
    appendFileSync(path(file, "format"), "\n## Creels\nheights: 1 30 · 4:6 22.5 · 8 6\n");
    const s = await save(file);
    expect(s.exit, s.text).toBe(0);
    expect(byHand(file)).toEqual({ 1: 30, 4: 22.5, 5: 22.5, 6: 22.5, 8: 6 });
    expect(read(file, "format")).toContain("\nheights: 1 30 · 4:6 22.5 · 8 6\n");
    expect(s.text).toContain("rows 4 to 6 22.5 pt high");
  });

  it("is set by `height` on a line of cells or rows, beside a look", async () => {
    const file = await creels();
    appendFileSync(path(file, "format"), "\n## Creels\nA1:D1: bold · height 30\nrow 5: height 24\n2:2: row height 18 pt\n");
    const s = await save(file);
    expect(s.exit, s.text).toBe(0);
    expect(byHand(file)).toEqual({ 1: 30, 2: 18, 5: 24 });
    expect(read(file, "format")).toMatch(/^A1: bold\nB1:C1: bold · align right$/mu);
  });

  it("changes, and fits its text again where it is taken off or asked to fit", async () => {
    const file = await creels();
    const fitted = sheetOf(file).rows.get(3)?.size;
    appendFileSync(path(file, "format"), "\n## Creels\nheights: 1 30 · 3 15 · 5 40\n");
    expect((await save(file)).exit).toBe(0);
    expect(byHand(file)).toEqual({ 1: 30, 3: 15, 5: 40 });
    edit(file, "format", "heights: 1 30 · 3 15 · 5 40", "heights: 1 36 · 3 fit");
    const s = await save(file);
    expect(s.exit, s.text).toBe(0);
    expect(byHand(file)).toEqual({ 1: 36 });
    expect(sheetOf(file).rows.get(3)?.size).toBe(fitted);
  });

  it("is refused past Excel's 409 points, with what to write", async () => {
    const file = await creels();
    appendFileSync(path(file, "format"), "\n## Creels\nheights: 2 900\nB:B: height 20\n");
    const s = await save(file);
    expect(s.exit).toBe(1);
    expect(s.text).toContain("from 1 to 409");
    expect(s.text).toContain("`4:9: height 20`");
    expect(byHand(file)).toEqual({});
  });
});

describe("hidden rows and columns", () => {
  it("are hidden by a line of the sheet's file or of format.md, and shown on its # lines", async () => {
    const file = await creels();
    appendFileSync(path(file, "sheet"), "hide column C\nhide rows 5 to 6\n");
    appendFileSync(path(file, "format"), "\n## Creels\n2:2: hidden\n");
    const s = await save(file);
    expect(s.exit, s.text).toBe(0);
    expect(hidden(file)).toEqual({ rows: [2, 5, 6], cols: [3] });
    expect(read(file, "sheet")).toContain("\n# hidden rows: 2, 5 to 6\n# hidden columns: C\n");
    expect(read(file, "sheet")).toContain("5 | Plover | 7 | 4 | dry");
  });

  it("follow their # line as it changes, and show again where it is taken out", async () => {
    const file = await creels();
    appendFileSync(path(file, "sheet"), "hide column C\nhide rows 5 to 6\n");
    expect((await save(file)).exit).toBe(0);
    edit(file, "sheet", "# hidden rows: 5 to 6\n", "# hidden rows: 3, 6\n");
    edit(file, "sheet", "# hidden columns: C\n", "");
    const s = await save(file);
    expect(s.exit, s.text).toBe(0);
    expect(hidden(file)).toEqual({ rows: [3, 6], cols: [] });
    appendFileSync(path(file, "sheet"), "unhide row 3\n");
    expect((await save(file)).exit).toBe(0);
    expect(hidden(file)).toEqual({ rows: [6], cols: [] });
    edit(file, "sheet", "# hidden rows: 6\n", "# hidden rows:\n");
    expect((await save(file)).exit).toBe(0);
    expect(hidden(file)).toEqual({ rows: [], cols: [] });
  });

  it("are whole lines: cells asked to hide are refused with the rows and the columns to write", async () => {
    const file = await creels();
    appendFileSync(path(file, "format"), "\n## Creels\nB2:C3: hidden\n");
    const s = await save(file);
    expect(s.exit).toBe(1);
    expect(s.text).toContain("`2:3: hidden` or `B:C: hidden`");
    expect(hidden(file)).toEqual({ rows: [], cols: [] });
  });
});
