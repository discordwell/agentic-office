// `May · copy of April` in book.md makes May all that April is: its cells, looks, rules, lists, merges, table, chart,
// notes, links, printing and names, each reading May's own cells where April's reads April's and any other sheet
// where April's does. `figures empty` leaves out its typed numbers, but those a formula reads in a fixed cell. The
// copy is made before the save's other lines, so a line for it in the same save changes it.
import { appendFileSync, copyFileSync, existsSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { storedPoints } from "./testing/chart-xml.ts";
import { copied, removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const save = (file: string) => runAo(["save", file], NO_RENDERER);
const inFolder = (file: string, path: string): string => join(`${file}.ao`, path);
const read = (file: string, path: string): string => readFileSync(inFolder(file, path), "utf8");

function change(path: string, how: (text: string) => string): void {
  const was = readFileSync(path, "utf8");
  const now = how(was);
  expect(now).not.toBe(was);
  writeFileSync(path, now);
}
/** The lines put into book.md right under April's. */
const underApril = (file: string, ...lines: readonly string[]): void =>
  change(inFolder(file, "book.md"), (t) => t.replace(/^\d\. April.*$/mu, (l) => [l, ...lines].join("\n")));

const HIRES = [
  ["Punt", 4, 12],
  ["Skiff", 9, 10],
  ["Punt", 6, 12],
  ["Canoe", 5, 8],
] as const;
const DAY = 46113;
const sum = (xs: readonly number[]): number => xs.reduce((a, b) => a + b, 0);
const NET = HIRES.map(([, hours, rate]) => hours * rate * 0.9);

/** A month of boats hired out, with one of each thing on a sheet that reads the sheet's own cells. */
function april(): XSheet {
  const s = new XSheet("April");
  s.put(1, 1, { v: "April hires", s: "title" });
  s.merges.push("A1:F1");
  s.line(2, 5, [{ v: "Deposit" }, { v: 0.1, s: "percentInput" }]);
  s.line(4, 1, ["Day", "Boat", "Hours", "Rate", "Kept", "Net", "", "Boats", "", "Repair", "Cost"].map((v) => (v === "" ? null : { v, s: "header" })));
  for (const [k, [boat, hours, rate]] of HIRES.entries()) {
    const r = 5 + k;
    s.line(r, 1, [
      { v: DAY + k, s: "date" },
      { v: boat },
      { v: hours },
      { v: rate, s: "decimal" },
      { f: `C${r}*D${r}*$F$2`, v: hours * rate * 0.1, s: "decimal" },
      { f: `C${r}*D${r}-E${r}`, v: NET[k] ?? 0, s: "decimal" },
    ]);
  }
  s.line(9, 1, [{ v: "Total", s: "total" }, null, { f: "SUM(C5:C8)", v: 24, s: "total" }, null, null, { f: "SUM(F5:F8)", v: sum(NET), s: "total" }]);
  s.line(11, 1, [{ v: "Brought forward" }, null, null, null, null, { f: "Year!B2", v: 80, s: "decimal" }]);
  s.line(12, 1, [{ v: "At the deposit" }, null, null, null, null, { f: "Deposit", v: 0.1, s: "percent" }]);
  s.line(13, 1, [{ v: "Repairs" }, null, null, null, null, { f: "SUM(Repairs[Cost])", v: 30, s: "decimal" }]);
  for (const [k, boat] of ["Punt", "Skiff", "Canoe"].entries()) s.put(5 + k, 8, { v: boat });
  s.line(5, 10, [{ v: "Oar" }, { v: 18 }]);
  s.line(6, 10, [{ v: "Rope" }, { v: 12 }]);
  s.tables.push({ name: "Repairs", ref: "J4:K6", totals: false, columns: [{ name: "Repair" }, { name: "Cost" }] });
  s.cols.push({ min: 1, max: 1, width: 18 }, { min: 6, max: 6, width: 13 });
  s.conditional.push({ sqref: "F5:F8", formula: "F5>April!$F$11", dxf: "good" });
  s.x14Conditional.push({ sqref: "C5:C8", formula: "C5>April!$F$13/5", dxf: "bold" });
  s.validations.push({ sqref: "B5:B8", type: "list", formula1: "$H$5:$H$7" });
  s.hyperlinks.push({ ref: "A9", display: "Total", location: "April!A1" }, { ref: "A11", display: "Brought forward", location: "Year!B2" });
  s.notes.push({ ref: "C6", author: "Quay", text: "Rained off early" });
  s.sparklines.push({ color: "1F4E79", lines: [{ ref: "G9", data: "April!C5:C8" }] });
  s.chart = {
    title: "April net by day",
    from: [0, 15],
    to: [6, 30],
    fill: "1F4E79",
    series: [{ name: "April!$F$4", cat: "April!$B$5:$B$8", val: "April!$F$5:$F$8" }],
    cache: [{ cat: HIRES.map(([boat]) => boat), val: NET }],
  };
  return s;
}

/** April and Year, April's line in book.md with its panes and printing set by a first save. */
async function opened(): Promise<string> {
  const y = new XSheet("Year");
  y.line(1, 1, [{ v: "Month", s: "header" }, { v: "Net", s: "header" }]);
  y.line(2, 1, [{ v: "March" }, { v: 80 }]);
  y.line(3, 1, [{ v: "April" }, { f: "April!F9", v: sum(NET) }]);
  const names = [
    { name: "Deposit", formula: "April!$F$2" },
    { name: "Hours", formula: "April!$C$5:$C$8", local: 0 },
  ];
  const file = written("Boats.xlsx", writeXlsx({ title: "Boats", sheets: [april(), y], names, date1904: false }));
  await runAo(["open", file], NO_RENDERER);
  change(inFolder(file, "book.md"), (t) =>
    t.replace(/^1\. April(?= · opens here$)/mu, '1. April · frozen at A5 · prints row 4 atop each page · A4 · one page wide · one page tall · landscape · header "&CApril hires"'),
  );
  const set = await save(file);
  expect(set.exit, set.text).toBe(0);
  return file;
}

/** The saved file laid out afresh by a second ao. */
async function afresh(file: string): Promise<string> {
  const copy = copied(file, "Afresh.xlsx");
  expect((await runAo(["open", copy], NO_RENDERER)).exit).toBe(0);
  return copy;
}
const section = (text: string, sheet: string): string =>
  new RegExp(String.raw`^## ${sheet}\n(.*?)(?=^## |$(?![\s\S]))`, "msu").exec(text)?.[1]?.trimEnd() ?? "";
const lineOf = (text: string, start: string): string => text.split("\n").find((l) => l.startsWith(start)) ?? "";
/** April's words as May's say them. */
const asMay = (text: string): string =>
  text.replaceAll("April!", "May!").replaceAll("# April", "# May").replaceAll("on April", "on May").replaceAll("Repairs[", "Repairs_2[").replaceAll("table Repairs", "table Repairs_2");

describe("a sheet copied by its line in book.md", () => {
  it("is all the first is, reading its own cells where the first reads its own", async () => {
    const file = await opened();
    underApril(file, "May · copy of April");
    const saved = await save(file);
    expect(saved.exit, saved.text).toBe(0);
    const now = await afresh(file);
    expect(read(now, "sheets/May.md")).toBe(asMay(read(now, "sheets/April.md")));
    expect(section(read(now, "format.md"), "May")).toBe(asMay(section(read(now, "format.md"), "April")));
    expect(section(read(now, "charts.md"), "May")).toBe(asMay(section(read(now, "charts.md"), "April")));
    const book = read(now, "book.md");
    // The workbook still opens on April, which its line alone says.
    expect(`${lineOf(book, "2. May").slice("2. May".length)} · opens here`).toBe(lineOf(book, "1. April").slice("1. April".length));
    expect(lineOf(book, "3. ")).toBe("3. Year");
    const names = read(now, "names.md");
    expect(names).toContain("Deposit: April!$F$2");
    expect(names).toContain("Deposit (on May): May!$F$2");
    expect(names).toContain("Hours (on May): May!$C$5:$C$8");
    // The formula to another sheet still reads it, and Year still reads April.
    expect(read(now, "sheets/May.md")).toContain("F11: =Year!B2");
    expect(read(now, "sheets/Year.md")).toContain("=April!F9");
  });

  it("names in the receipt what the copy reads elsewhere, and what still says or dates the first", async () => {
    const file = await opened();
    underApril(file, "May · copy of April");
    const { text } = await save(file);
    expect(text).toContain("- May, a copy of April: 1 chart copied, reading May's cells where April's reads April's; table Repairs is Repairs_2 there; ");
    expect(text).toContain("1 formula reads another sheet, as April's does: F11 =Year!B2");
    expect(text).toContain('- May still says April in A1 "April hires", its page header or footer "April hires", chart 1\'s title "April net by day"');
    expect(text).toContain("- May's typed dates are still April's: A5:A8");
    expect(text).toContain('- May\'s notes are still April\'s: C6 "Rained off early"');
  });

  it("holds none of the typed numbers with `figures empty`, but the one a formula reads in a fixed cell", async () => {
    const file = await opened();
    underApril(file, "May · copy of April, figures empty");
    const saved = await save(file);
    expect(saved.exit, saved.text).toBe(0);
    expect(saved.text).toContain("10 typed numbers emptied, C5:D8 and K5:K6");
    expect(saved.text).toContain("and so does F2, which formulas read in its fixed cell");
    const may = read(await afresh(file), "sheets/May.md");
    expect(may).toContain("5 | 2026-04-01 | Punt |  |  | → 0.00 | → 0.00");
    expect(may).toContain("F2: 10.00%");
    expect(lineOf(may, "9 | Total")).toContain("=SUM(C5:C8) → $0");
    expect(may).toContain("F12: =Deposit → 10.0%");
  });

  it("draws no figure of the first on the chart of a copy whose figures are empty", async () => {
    const s = new XSheet("April");
    s.line(1, 1, [{ v: "Boat", s: "header" }, { v: "Hours", s: "header" }]);
    for (const [k, [boat, hours]] of HIRES.entries()) s.line(k + 2, 1, [{ v: `${boat} ${k + 1}` }, { v: hours }]);
    s.chart = {
      title: "Hours",
      from: [3, 1],
      to: [9, 14],
      series: [{ name: "April!$B$1", cat: "April!$A$2:$A$5", val: "April!$B$2:$B$5" }],
      cache: [{ cat: HIRES.map(([boat], k) => `${boat} ${k + 1}`), val: HIRES.map(([, hours]) => hours) }],
    };
    const file = written("Hours.xlsx", writeXlsx({ title: "Hours", sheets: [s], names: [], date1904: false }));
    await runAo(["open", file], NO_RENDERER);
    underApril(file, "May · copy of April, figures empty");
    const saved = await save(file);
    expect(saved.exit, saved.text).toBe(0);
    expect(storedPoints(file, "April")[1]).toEqual(HIRES.map(([, hours]) => String(hours)));
    expect(storedPoints(file, "May")[1]).toEqual([]);
  });

  it("takes the save's own lines for it, in a new file or in the first's file copied, and other sheets' formulas on it", async () => {
    const file = await opened();
    underApril(file, "May · copy of April, figures empty · portrait", "June · copy of April");
    writeFileSync(inFolder(file, "sheets/May.md"), "A1: May hires\nC5: 7\nD5: 12\nA15: Swans on the slip since April\n");
    copyFileSync(inFolder(file, "sheets/April.md"), inFolder(file, "sheets/June.md"));
    change(inFolder(file, "sheets/June.md"), (t) => t.replace("A1: April hires", "A1: June hires").replace("5 | 2026-04-01 | Punt | 4 |", "5 | 2026-06-02 | Punt | 8 |"));
    appendFileSync(inFolder(file, "sheets/Year.md"), "A4: May\nB4: =May!F9\n");
    appendFileSync(inFolder(file, "format.md"), "\n## May\nA15: bold\n");
    const saved = await save(file);
    expect(saved.exit, saved.text).toBe(0);
    // What the save's own lines say is the agent's word, not one left over.
    expect(saved.text).toContain("May still says April in its page header or footer");
    const now = await afresh(file);
    const may = read(now, "sheets/May.md");
    expect(may).toContain("A1: May hires");
    expect(may).toContain("5 | 2026-04-01 | Punt | 7 | 12.00 | → 8.40 | → 75.60");
    expect(may).toContain("A15: Swans on the slip");
    expect(lineOf(read(now, "book.md"), "2. May")).not.toContain("landscape");
    const june = read(now, "sheets/June.md");
    expect(june).toContain("A1: June hires");
    expect(june).toContain("5 | 2026-06-02 | Punt | 8 | 12.00 | → 9.60 | → 86.40");
    expect(june).toContain("6 | 2026-04-02 | Skiff | 9 |");
    expect(read(now, "sheets/Year.md")).toContain("4 | May | =May!F9 → $76");
    expect(read(now, "sheets/April.md")).toContain("A1: April hires");
  });

  it("can be a copy of a copy, each where its line stands, and one undo takes all of them back", async () => {
    const file = await opened();
    const was = readFileSync(file);
    underApril(file, "May · copy of April with the figures empty", "June · copy of May");
    writeFileSync(inFolder(file, "sheets/May.md"), "C5: 7\n");
    const saved = await save(file);
    expect(saved.exit, saved.text).toBe(0);
    const tabs = read(file, "book.md").match(/^\d\. \w+/gmu);
    expect(tabs).toEqual(["1. April", "2. May", "3. June", "4. Year"]);
    expect(read(file, "sheets/June.md")).toContain("F13: =SUM(Repairs_3[Cost]) → 0.00");
    expect(saved.text).toContain("June holds May as it was before this save: the lines written on May are not on June");
    expect((await runAo(["undo", file], NO_RENDERER)).exit).toBe(0);
    expect(readFileSync(file).equals(was)).toBe(true);
  });

  it("shows figures typed into it later as the first shows its own", async () => {
    const file = await opened();
    underApril(file, "May · copy of April · figures empty");
    expect((await save(file)).exit).toBe(0);
    change(inFolder(file, "sheets/May.md"), (t) => `${t.trimEnd()}\nC5: 40\nD5: 9\nC6: 12\n`);
    const saved = await save(file);
    expect(saved.exit, saved.text).toBe(0);
    expect(saved.text).not.toContain("took the look");
    expect(read(file, "sheets/May.md")).toContain("5 | 2026-04-01 | Punt | 40 | 9.00 |");
  });

  it("is refused by what to write where the book holds no such sheet, or holds its name already, and its file waits", async () => {
    const file = await opened();
    underApril(file, "May · copy of Aprl", "Year · copy of April", "June · copy of April");
    writeFileSync(inFolder(file, "sheets/May.md"), "A1: May hires\n");
    const saved = await save(file);
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain("May · copy of Aprl: the book holds no sheet Aprl to copy: it holds April, June, Year.");
    expect(saved.text).toContain("the book holds a sheet Year already, and a copy is a new sheet: give the copy's line a name no sheet has");
    expect(saved.text).toContain("Kept as you wrote them, to fix: sheets/May.md.");
    expect(readFileSync(inFolder(file, "sheets/May.md"), "utf8")).toBe("A1: May hires\n");
    expect(existsSync(inFolder(file, "sheets/June.md"))).toBe(true);
  });
});
