// A total under the rows of a table that stands inside the table is its totals row, as Excel has it, so a formula over a
// column, =SUM(Harvest[Kilos]), adds the rows and not the total with them. A save that puts one there makes it that row;
// one it cannot make so, with a typed figure in it or rows under it, is named with what to write; one an older file holds
// is named where a formula counts it.
import { appendFileSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { packageOf, textOf } from "./testing/parts-read.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const STORE = "sheets/Store.md";
const ROWS = [["Oats", 7, 350], ["Rye", 2, 90], ["Corn", 9, 450], ["Spelt", 4, 100]] as const;
const TOTAL = ["A6: Total", "B6: =SUM(B2:B5)", "C6: =SUM(C2:C5)"];
const NOW = 'Store row 6 is the totals row of table Harvest now, which formulas over the table\'s columns leave out';

/** Sheet Store: Crop, Sacks and Kilos of four crops, 22 sacks and 990 kilos; with `total`, a Total row in table Harvest over it. */
function store(total: "with a total" | null = null, reader: string | null = "SUM(Harvest[Kilos])"): string {
  const s = new XSheet("Store");
  s.line(1, 1, ["Crop", "Sacks", "Kilos"].map((v) => ({ v })));
  ROWS.forEach((row, k) => s.line(k + 2, 1, row.map((v) => ({ v }))));
  if (reader !== null) s.line(1, 5, [{ v: "All kilos" }]);
  if (reader !== null) s.put(2, 5, { f: reader, v: total === null ? 990 : 1980 });
  if (total !== null) {
    s.line(6, 1, [{ v: "Total" }, { f: "SUM(B2:B5)", v: 22 }, { f: "SUM(C2:C5)", v: 990 }]);
    s.tables.push({ name: "Harvest", ref: "A1:C6", columns: ["Crop", "Sacks", "Kilos"].map((name) => ({ name })), totals: false });
  }
  return bookFile("Store.xlsx", [s]);
}

const at = (file: string, path: string): string => join(`${file}.ao`, path);
const open = async (file: string): Promise<string> => (await runAo(["open", file], NO_RENDERER)).text;
async function save(file: string, exit = 0): Promise<string> {
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit, r.text).toBe(exit);
  return r.text;
}
const add = (file: string, ...lines: readonly string[]): void => appendFileSync(at(file, STORE), `${lines.join("\n")}\n`);
function edit(file: string, change: (text: string) => string): void {
  const was = readFileSync(at(file, STORE), "utf8");
  expect(change(was)).not.toBe(was);
  writeFileSync(at(file, STORE), change(was));
}
/** Opens the file and makes its range the table Harvest in one save with `lines` on the sheet. */
async function made(file: string, range: string, ...lines: readonly string[]): Promise<string> {
  await open(file);
  add(file, ...lines);
  appendFileSync(at(file, "format.md"), `${range}: table Harvest\n`);
  return await save(file);
}

/** The table's part, and its columns by name with what each says of its total. */
function tableOf(file: string): { readonly root: string; readonly filter: string | undefined; readonly totals: Record<string, string> } {
  const xml = textOf(packageOf(file), "/xl/tables/table1.xml");
  const columns = [...xml.matchAll(/<tableColumn\b([^>]*?)(?:\/>|>(.*?)<\/tableColumn>)/gu)];
  const said = (attrs: string, body: string): string =>
    / totalsRowLabel="([^"]*)"/u.exec(attrs)?.[1] ??
    (attrs.includes('totalsRowFunction="custom"') ? `=${/<totalsRowFormula>(.*?)<\/totalsRowFormula>/u.exec(body)?.[1] ?? "?"}` : "");
  return {
    root: /<table [^>]*>/u.exec(xml)?.[0].replace(/ (?:xmlns|id|name|displayName)="[^"]*"/gu, "") ?? "",
    filter: /<autoFilter ref="([^"]*)"/u.exec(xml)?.[1],
    totals: Object.fromEntries(columns.map((m) => [/ name="([^"]*)"/u.exec(m[1] ?? "")?.[1] ?? "", said(m[1] ?? "", m[2] ?? "")])),
  };
}
const WITH_TOTAL = { root: '<table totalsRowCount="1" ref="A1:C6">', filter: "A1:C5", totals: { Crop: "Total", Sacks: "=SUM(B2:B5)", Kilos: "=SUM(C2:C5)" } };

/** What the formula in the cell gives, as the file stores it. */
function stored(file: string, row: number, col: number): number | null {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const c = m.model.sheets[0]?.cells.get(row, col)?.cached;
  return c?.kind === "number" ? c.n : null;
}

describe("a total a save puts in a table's last row", () => {
  it("is the totals row of a table made over it", async () => {
    const file = store();
    const text = await made(file, "A1:C6", ...TOTAL);
    expect(tableOf(file)).toEqual(WITH_TOTAL);
    expect(stored(file, 2, 5)).toBe(990);
    expect(text).toContain(NOW);
  });

  it("is so where it is a new row under the table's last", async () => {
    const file = store();
    await made(file, "A1:C5");
    edit(file, (t) => t.replace(/^(5 \|.*)$/mu, "$1\n+ | Total | =SUM(B2:B5) | =SUM(C2:C5)"));
    expect(await save(file)).toContain(NOW);
    expect(tableOf(file)).toEqual(WITH_TOTAL);
    expect(stored(file, 2, 5)).toBe(990);
  });

  it("follows what is written in it, and rows added above it", async () => {
    const file = store();
    await made(file, "A1:C6", ...TOTAL);
    edit(file, (t) => t.replace(/^(5 \|.*)$/mu, "$1\n+ | Barley | 6 | 200").replace("6 | Total | =SUM(B2:B5)", "6 | All | =MAX(B2:B5)"));
    await save(file);
    const { totals, filter } = tableOf(file);
    expect({ ...totals, filter }).toEqual({ Crop: "All", Sacks: "=MAX(B2:B6)", Kilos: "=SUM(C2:C6)", filter: "A1:C6" });
    expect(stored(file, 2, 5)).toBe(1190);
  });

  it("goes with its line, and leaves a table without one", async () => {
    const file = store();
    await made(file, "A1:C6", ...TOTAL);
    add(file, "delete row 6");
    await save(file);
    expect(tableOf(file)).toEqual({ root: '<table ref="A1:C5">', filter: "A1:C5", totals: { Crop: "", Sacks: "", Kilos: "" } });
    expect(stored(file, 2, 5)).toBe(990);
    add(file, "6 | Barley | 6 | 200");
    await save(file);
    expect(tableOf(file).root).toBe('<table ref="A1:C6">');
    expect(stored(file, 2, 5)).toBe(1190);
  });

  it("stays where a formula reads it by its name", async () => {
    const file = store(null, null);
    await made(file, "A1:C6", ...TOTAL);
    add(file, "E3: =Harvest[[#Totals],[Kilos]]");
    await save(file);
    add(file, "delete row 6");
    expect(await save(file, 1)).toContain("Harvest[[#Totals],[Kilos]]");
    expect(tableOf(file)).toEqual(WITH_TOTAL);
  });
});

describe("a total inside a table that is not its totals row", () => {
  it("with typed figures is named with the formulas to write, which make it that row", async () => {
    const file = store();
    const text = await made(file, "A1:C6", "A6: Total", "B6: 22", "C6: 990");
    expect(text).toContain(
      "Store row 6 is a total inside table Harvest, so E2 counts it with the rows it adds: write B6 as =SUM(Harvest[Sacks]) and C6 as =SUM(Harvest[Kilos]), and the save makes the row the table's totals row",
    );
    edit(file, (t) => t.replace("6 | Total | 22 | 990", "6 | Total | =SUM(Harvest[Sacks]) | =SUM(Harvest[Kilos])"));
    expect(await save(file)).toContain(NOW);
    expect([stored(file, 6, 2), stored(file, 6, 3), stored(file, 2, 5)]).toEqual([22, 990, 990]);
  });

  it("between the rows is named with the formulas that leave it out", async () => {
    const file = store();
    const text = await made(file, "A1:C5", "A4: Both", "B4: =SUM(B2:B3)", "C4: =SUM(C2:C3)");
    expect(text).toContain("write C4 as =SUBTOTAL(9,C2:C3) and E2 as =SUBTOTAL(9,Harvest[Kilos]), which leaves out the rows that are SUBTOTALs themselves");
    edit(file, (t) => t.replace(/=SUM\(C2:C3\)/u, "=SUBTOTAL(9,C2:C3)").replace("=SUM(Harvest[Kilos])", "=SUBTOTAL(9,Harvest[Kilos])"));
    expect(await save(file)).not.toContain("a total inside table");
    expect(stored(file, 2, 5)).toBe(540);
  });

  it("that a file came with is named by the open where a formula counts it, and there alone", async () => {
    const line = "# row 6 is a total inside table Harvest, so E2 counts it with the rows it adds";
    const counted = store("with a total");
    await open(counted);
    expect(readFileSync(at(counted, STORE), "utf8").split(line)).toHaveLength(2);
    const alone = store("with a total", "SUM(B2:B5)");
    await open(alone);
    expect(readFileSync(at(alone, STORE), "utf8")).not.toContain("a total inside table");
  });

  it("is left as it is in a file a save writes elsewhere in", async () => {
    const file = store("with a total");
    await open(file);
    const was = textOf(packageOf(file), "/xl/tables/table1.xml");
    add(file, "G1: Seen");
    expect(await save(file)).not.toContain("a total inside table");
    expect(textOf(packageOf(file), "/xl/tables/table1.xml")).toBe(was);
  });
});
