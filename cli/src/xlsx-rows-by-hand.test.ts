// A row put in a sheet's file by hand, its line typed among the others with the rows below numbered on, or left with
// their numbers, or with no number of its own, is a new row: those below move with their looks, and a total counts it.
// A row whose line is taken out, the others numbered up, is a row deleted. Each result is read from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const inFolder = (file: string, name: string): string => join(`${file}.ao`, name);
const save = (file: string) => runAo(["save", file], NO_RENDERER);

/** A sheet of creels with a bold total under them, the total read on a second sheet, saved. */
async function creels(): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Creels.xlsx");
  await runAo(["new", file], NO_RENDERER);
  writeFileSync(inFolder(file, "sheets/Sheet1.md"), "1 | Creel | Whelks | Cost\n2 | North | 4 | 12\n3 | South | 7 | 21\n4 | Middle | 5 | 15\n5 | Total | =SUM(B2:B4) | =SUM(C2:C4)\n");
  writeFileSync(inFolder(file, "sheets/Sum.md"), "A1: Cost of all\nB1: =Sheet1!C5\n");
  expect((await save(file)).exit).toBe(0);
  const format = inFolder(file, "format.md");
  writeFileSync(format, readFileSync(format, "utf8").replace("## Sheet1\n", "## Sheet1\nA5:C5: bold · top border\n"));
  const said = await save(file);
  expect(said.exit, said.text).toBe(0);
  return file;
}
async function edited(file: string, edit: (text: string) => string) {
  const path = inFolder(file, "sheets/Sheet1.md");
  const [was, now] = [readFileSync(path, "utf8"), edit(readFileSync(path, "utf8"))];
  expect(now).not.toBe(was);
  writeFileSync(path, now);
  return save(file);
}

/** Each row's cells of the sheet at `at`, a formula as stored; a bold row starts with *. */
function rowsOf(file: string, at = 0): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[at];
  return (s?.cells.rowNumbers() ?? []).map((row) => {
    const cells = [...(s?.cells.row(row) ?? [])];
    const shown = cells.map((c) => (c.formula !== null ? `=${c.formula.stored}` : c.cached?.kind === "number" ? String(c.cached.n) : c.cached?.kind === "text" ? c.cached.s : ""));
    return `${row} ${shown.join(" ")}`;
  });
}
const boldRows = (file: string): string => readFileSync(inFolder(file, "format.md"), "utf8").split("\n").filter((l) => l.includes("bold") && !l.startsWith("#")).join("\n");

const PUT_IN = ["1 Creel Whelks Cost", "2 North 4 12", "3 South 7 21", "4 Middle 5 15", "5 Outer 9 27", "6 Total =SUM(B2:B5) =SUM(C2:C5)"];

describe("a row put in by hand", () => {
  it.each([
    ["with the total numbered on", (t: string) => t.replace("5 | Total", "5 | Outer | 9 | 27\n6 | Total")],
    ["with the total's formulas counting it", (t: string) => t.replace(/5 \| Total.*/u, "5 | Outer | 9 | 27\n6 | Total | =SUM(B2:B5) | =SUM(C2:C5) → 75")],
    ["with the total left at its number", (t: string) => t.replace("5 | Total", "5 | Outer | 9 | 27\n5 | Total")],
    ["with no number", (t: string) => t.replace("5 | Total", "| Outer | 9 | 27 |\n5 | Total")],
  ])("over a total, %s, is counted by it, and the total keeps its look", async (_, edit) => {
    const file = await creels();
    const { exit, text } = await edited(file, edit);
    expect(exit, text).toBe(0);
    expect(rowsOf(file)).toEqual(PUT_IN);
    expect(boldRows(file)).toMatch(/^A6:C6: bold/u);
    expect(boldRows(file)).not.toMatch(/A5/u);
    expect(rowsOf(file, 1)[0]).toContain("=Sheet1!C6");
    expect(text).toContain("read as a row put in under row 4");
  });

  it("among the rows, those below numbered on and one of them changed, moves them", async () => {
    const file = await creels();
    const { exit, text } = await edited(file, (t) =>
      t.replace(/3 \| South[^]*?5 \| Total/u, "3 | East | 2 | 6\n4 | Inner | 1 | 3\n5 | South | 8 | 21\n6 | Middle | 5 | 15\n7 | Total").concat("A9: Weighed in May\n"),
    );
    expect(exit, text).toBe(0);
    expect(rowsOf(file)).toEqual(["1 Creel Whelks Cost", "2 North 4 12", "3 East 2 6", "4 Inner 1 3", "5 South 8 21", "6 Middle 5 15", "7 Total =SUM(B2:B6) =SUM(C2:C6)", "9 Weighed in May"]);
    expect(boldRows(file)).toMatch(/^A7:C7: bold/u);
  });
});

it("a row with the number of one whose own line follows is not written over it where the file cannot be read so", async () => {
  const file = await creels();
  const { exit, text } = await edited(file, (t) => t.replace("5 | Total", "5 | Outer | 9 | 27\n5 | Total").concat("B7: =C5/B5\n"));
  expect(exit).toBe(1);
  expect(text).toContain("row 5's own line is line");
  expect(rowsOf(file).slice(4)).toEqual(["5 Total =SUM(B2:B4) =SUM(C2:C4)", "7 =C5/B5"]);
});

it("a row's line taken out, the others numbered up, is that row deleted", async () => {
  const file = await creels();
  const { exit, text } = await edited(file, (t) => t.replace(/3 \| South.*\n/u, "").replace("4 | Middle", "3 | Middle").replace("5 | Total", "4 | Total"));
  expect(exit, text).toBe(0);
  expect(rowsOf(file)).toEqual(["1 Creel Whelks Cost", "2 North 4 12", "3 Middle 5 15", "4 Total =SUM(B2:B3) =SUM(C2:C3)"]);
  expect(boldRows(file)).toMatch(/^A4:C4: bold/u);
  expect(rowsOf(file, 1)[0]).toContain("=Sheet1!C4");
});

describe("rows that stay where they are", () => {
  it("are those typed in another order under the same numbers", async () => {
    const file = await creels();
    const { exit, text } = await edited(file, (t) => t.replace("2 | North | 4 | 12\n3 | South | 7 | 21", "2 | South | 7 | 21\n3 | North | 4 | 12"));
    expect(exit, text).toBe(0);
    expect(rowsOf(file)).toEqual(["1 Creel Whelks Cost", "2 South 7 21", "3 North 4 12", "4 Middle 5 15", "5 Total =SUM(B2:B4) =SUM(C2:C4)"]);
    expect(text).not.toContain("put in");
  });

  it("are a total typed over and a line under it", async () => {
    const file = await creels();
    const { exit, text } = await edited(file, (t) => t.replace(/5 \| Total.*/u, "5 | Sum | =SUM(B2:B4) | =SUM(C2:C4)\n6 | With tax |  | =C5*1.2"));
    expect(exit, text).toBe(0);
    expect(rowsOf(file)[4]).toBe("5 Sum =SUM(B2:B4) =SUM(C2:C4)");
    expect(rowsOf(file)[5]).toMatch(/^6 With tax +=C5\*1\.2$/u);
    expect(text).not.toContain("put in");
  });
});
