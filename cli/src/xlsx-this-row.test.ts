// A formula in a table reads its own row as Excel shows it, =[@Weight]*2 or =Cones[@Weight]*2. The file holds that as
// Cones[[#This Row],[Weight]], the table's name before it. A column named with no table before it is refused in a cell
// of no table, and a table's own row in a row it has no data in. Each formula is read from the saved file.
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { appendFileSync, readFileSync, rmSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const CONES = "A1: Cone\nB1: Glaze\nC1: Weight\nD1: Sum\nA2: Alder\nB2: 3\nC2: 4\nA3: Birch\nB3: 5\nC3: 6\n";
const SHEET = "sheets/Sheet1.md";

const add = (file: string, path: string, lines: string): void =>
  appendFileSync(join(`${file}.ao`, path), lines);
const save = (file: string): ReturnType<typeof runAo> => runAo(["save", file], NO_RENDERER);

/** A new workbook with the table Cones on A1:D3, its last column empty; `cells` are typed in the save that makes it. */
async function made(cells: string): Promise<{ file: string; exit: number; text: string }> {
  const file = written("Cones.xlsx", new Uint8Array());
  rmSync(file);
  await runAo(["new", file], NO_RENDERER);
  add(file, SHEET, CONES + cells);
  add(file, "format.md", "## Sheet1\nA1:D3: table Cones\n");
  return { file, ...(await save(file)) };
}

async function cones(cells = ""): Promise<string> {
  const { file, exit } = await made(cells);
  expect(exit).toBe(0);
  return file;
}

/** Each formula of the saved sheet as the file's markup has it, with its value. */
function formulas(file: string): string[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const read = partXml(opened.doc, "/xl/worksheets/sheet1.xml");
  const cell = /<c r="([A-Z]+\d+)"[^>]*><f>([^<]*)<\/f>(?:<v>([^<]*)<\/v>)?/gu;
  const text = read?.ok === true ? read.xml.text : "";
  return [...text.matchAll(cell)].map(([, at, f, v]) => `${at} ${f} = ${v ?? "none"}`);
}

describe("a formula that reads its own row of a table", () => {
  it("is written in the file's form, with the table's name", async () => {
    const file = await cones();
    add(file, SHEET, "D2: =[@Weight]*2\nD3: =SUM(Cones[@[Glaze]:[Weight]])\n");
    add(file, SHEET, "F2: =Cones[@Weight]/2\nF3: =COUNTA(Cones[@])\n");
    const saved = await save(file);
    expect(saved.exit).toBe(0);
    expect(formulas(file)).toEqual([
      "D2 Cones[[#This Row],[Weight]]*2 = 8",
      "F2 Cones[[#This Row],[Weight]]/2 = 2",
      "D3 SUM(Cones[[#This Row],[Glaze]:[Weight]]) = 11",
      "F3 COUNTA(Cones[#This Row]) = 4",
    ]);
    expect((await save(file)).text).toMatch(/^Nothing to save/u);
  });

  it("is written so down a range, in a table the same save makes, a new column and a new row", async () => {
    const file = await cones("D2:D3: =[@Weight]*[@Glaze]\n");
    const row = (n: number, v: number): string => `D${n} Cones[[#This Row],[Weight]]*Cones[[#This Row],[Glaze]] = ${v}`;
    expect(formulas(file)).toEqual([row(2, 12), row(3, 30)]);
    add(file, SHEET, "insert 1 column after C · header Half · formula =[@Weight]/2\n");
    expect((await save(file)).exit).toBe(0);
    expect(formulas(file)).toContain("D3 Cones[[#This Row],[Weight]]/2 = 3");
    add(file, SHEET, "insert 1 row after 2\nA3: Cedar\nC3: 8\nE3: =[@Weight]*3\n");
    expect((await save(file)).text).not.toContain("not written");
    expect(formulas(file)).toContain("E3 Cones[[#This Row],[Weight]]*3 = 24");
  });

  it("is refused in a cell of no table, and the other lines are saved", async () => {
    const file = await cones();
    add(file, SHEET, "F2: =[@Weight]*2\nF3: =SUM(Cones[Weight])\n");
    const saved = await save(file);
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain(
      "F2 (empty) → =[@Weight]*2: not written, since =[@Weight]*2 names a column with no table before it",
    );
    expect(formulas(file)).toEqual(["F3 SUM(Cones[Weight]) = 10"]);
  });

  it("is refused in a row the table has no data in, a range line that runs past them among those", async () => {
    const file = await cones();
    add(file, SHEET, "F1: =Cones[@Weight]\nG2:G4: =Cones[@Weight]\nH2:H3: =Cones[@Weight]\n");
    const text = (await save(file)).text;
    expect(text.match(/reads this row of a table in a row the table has no data in/gu)).toHaveLength(2);
    expect(formulas(file).map((f) => f.slice(0, 2))).toEqual(["H2", "H3"]);
  });
});

describe("a formula that names a table's columns", () => {
  it("is written with each as its header spells it", async () => {
    const file = await cones();
    add(file, SHEET, "F1: =SUM(cones[WEIGHT])\nF2: =SUM(Cones[[glaze]:[ Weight ]])\nF3: =ROWS(Cones[])\n");
    add(file, SHEET, 'F4: =VLOOKUP("Birch",cones,3,0)\n');
    expect((await save(file)).exit).toBe(0);
    expect(formulas(file)).toEqual([
      "F1 SUM(Cones[Weight]) = 10",
      "F2 SUM(Cones[[Glaze]:[Weight]]) = 18",
      "F3 ROWS(Cones[#Data]) = 2",
      'F4 VLOOKUP("Birch",Cones[#Data],3,0) = 6',
    ]);
  });

  it("is refused with the table's headers where it has no such column, also in the save that makes it", async () => {
    const lines = "F1: =SUM(Cones[Tint])\nF2: =SUM(Cones[Weight])\nF3: =SUM(Cones[[Glaze],[Weight]])\n";
    const file = await cones();
    add(file, SHEET, lines);
    const { exit, text } = await save(file);
    expect(exit).toBe(1);
    expect(text).toContain("not written, since no column Cones[Tint]; its headers are Cone, Glaze, Weight, Sum");
    expect(text).toContain("=SUM(Cones[[Glaze],[Weight]]) names a part of a table in a form Excel does not read");
    expect(formulas(file)).toEqual(["F2 SUM(Cones[Weight]) = 10"]);
    const fresh = await made(lines);
    expect(fresh.text).toContain("no column Cones[Tint]; its headers are Cone, Glaze, Weight, Sum");
    expect(formulas(fresh.file)).toEqual(["F2 SUM(Cones[Weight]) = 10"]);
  });

  it("is refused in a colour rule", async () => {
    const file = await cones();
    add(file, "format.md", "conditional B2:B3: red when SUM(Cones[Weight])>4\n");
    expect((await save(file)).text).toContain("names a table, which no colour rule of Excel takes");
  });
});
