// A chart whose series reads words among its figures, a logger's "ERR" or a formula's empty text. Excel draws each as 0,
// so its line falls to the floor of the chart. The save that draws such a chart says so, and ao check of the file does,
// with a column that Excel draws right.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { copied, removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const LEVELS: readonly XCell[] = [31, 33, 32, 36, 35, 37, 34, 38].map((v) => ({ v }));
const words = (...at: readonly (readonly [number, XCell])[]): XCell[] => LEVELS.map((c, i) => at.find(([k]) => k === i)?.[1] ?? c);
const HOURS: readonly XCell[] = LEVELS.map((_, k) => ({ v: k + 6 }));

/** Sheet "Log": eight hours with the level read in each, by row from 2. */
function log(levels: readonly XCell[], hours: readonly XCell[] = HOURS): string {
  const s = new XSheet("Log");
  s.cols.push({ min: 1, max: 2, width: 12 });
  s.line(1, 1, [{ v: "Hour" }, { v: "Level" }]);
  for (const [k, level] of levels.entries()) s.line(k + 2, 1, [hours[k] ?? null, level]);
  return bookFile("Log.xlsx", [s]);
}
/** The save of the workbook with this chart line written: its answer. */
async function drawn(file: string, chart: string): Promise<string> {
  await runAo(["open", file], NO_RENDERER);
  const charts = join(`${file}.ao`, "charts.md");
  writeFileSync(charts, `${readFileSync(charts, "utf8").trimEnd()}\n## Log\nchart: ${chart} · at D2:L18 · categories A2:A9 · series B2:B9 named B1\n`);
  const { exit, text } = await runAo(["save", file], NO_RENDERER);
  expect(exit, text).toBe(0);
  return text;
}
const zeros = (text: string): string[] => text.split("\n").filter((l) => /as 0|a 0 for|at 1, 2, 3/u.test(l) && l.includes("chart 1"));
async function checked(now: string, ...old: string[]): Promise<string[]> {
  return zeros((await runAo(["check", now, ...old.flatMap((o) => ["--against", o])], NO_RENDERER)).text);
}

const ERR: XCell = { v: "ERR" };
const LINE = 'line "Level by hour"';
const SEEN = "its line falls to 0 at Log!B5 and B7, which hold words (\"ERR\" and \"n/a\"): Excel draws a text as 0";
const HELPER = "a helper column, `=IF(ISNUMBER(B5),B5,NA())` and so on down, as Excel draws no point for #N/A";

describe("a chart that reads words among its figures", () => {
  it("is named by the save that draws it and by a check of the file, with the cells and a column to read instead", async () => {
    const file = log(words([3, ERR], [5, { v: "n/a" }]));
    expect(zeros(await drawn(file, LINE))).toEqual([`- ⚑ Log chart 1 "Level by hour": ${SEEN}: let it read ${HELPER}, or empty those cells if their words say nothing`]);
    const line = `- sheet "Log", chart 1 "Level by hour": ${SEEN}. Let it read ${HELPER}, or empty those cells if their words say nothing. For #N/A join its empty cells by a line too (openpyxl: display_blanks = "span"), or LibreOffice draws it as 0.`;
    expect(await checked(file)).toEqual([line]);
    expect(await checked(file, copied(file, "Log as it was.xlsx"))).toEqual([]);
  });

  it("is named for the empty text of formulas, and by what draws each: an area, the values written on columns", async () => {
    const empty = words([6, { f: 'IF(A8>11,"",34)', v: "" }], [7, { f: 'IF(A9>11,"",38)', v: "" }]);
    expect((await drawn(log(empty), LINE)).split("\n").filter((l) => l.includes("⚑"))).toEqual([
      "- ⚑ Log chart 1 \"Level by hour\": its line falls to 0 at Log!B8:B9, which hold an empty text: Excel draws a text as 0: let it read a helper column, `=IF(ISNUMBER(B8),B8,NA())` and so on down, as Excel draws no point for #N/A",
    ]);
    expect(zeros(await drawn(log(words([3, ERR])), 'area "Level by hour"'))[0]).toContain("draw it as a line that is not stacked, from a helper column");
    expect(zeros(await drawn(log(words([3, ERR])), 'column "Level by hour" · data labels'))[0]).toContain("it writes a 0 for Log!B5, which holds a word (\"ERR\")");
    expect(zeros(await drawn(log(words([3, ERR])), 'column "Level by hour"'))).toEqual([]);
  });

  it("is named where a script wrote the formulas and the file holds none of their values, and not of a file that read the same", async () => {
    const unvalued = words([6, { f: 'IF(A8>11,"",34)' }], [7, { f: 'IF(A9>11,"",38)' }]);
    const drew = log(unvalued);
    await drawn(drew, LINE);
    const file = copied(drew, "Log now.xlsx");
    const SAID = "its line falls to 0 at Log!B8:B9, which hold an empty text";
    expect((await checked(file))[0]).toContain(SAID);
    expect((await checked(file, log(unvalued)))[0]).toContain(SAID);
    expect(await checked(file, copied(drew, "Log as it was.xlsx"))).toEqual([]);
  });

  it("is named where one word among the X values of a scatter puts every point at 1, 2, 3", async () => {
    const hours = HOURS.map((h, k): XCell => (k === 2 ? { v: "noon" } : h));
    const [line, ...rest] = zeros(await drawn(log(LEVELS, hours), 'scatter "Level by hour"'));
    expect(rest).toEqual([]);
    expect(line).toContain('Log!A4 holds a word ("noon") among its X values, and Excel then sets every point at 1, 2, 3 and so on: let it read its X values from a helper column, `=IF(ISNUMBER(A4),A4,NA())`');
  });

  it("is done with once the chart reads the column it was told to, whose #N/A is no error to clear", async () => {
    const file = log(words([3, ERR], [5, { v: "n/a" }]));
    await drawn(file, LINE);
    const charts = join(`${file}.ao`, "charts.md");
    const sheet = join(`${file}.ao`, "sheets/Log.md");
    writeFileSync(sheet, `${readFileSync(sheet, "utf8").trimEnd()}\nC1: Level drawn\nC2:C9: =IF(ISNUMBER(B2),B2,NA())\n`);
    writeFileSync(charts, readFileSync(charts, "utf8").replace("series Log!B2:B9 named Log!B1", "series Log!C2:C9 named Log!C1"));
    const { exit, text } = await runAo(["save", file], NO_RENDERER);
    expect(exit, text).toBe(0);
    expect(readFileSync(charts, "utf8")).toContain("series Log!C2:C9 named Log!C1");
    expect(text.split("\n").filter((l) => l.includes("⚑"))).toEqual([]);
    expect((await runAo(["check", file], NO_RENDERER)).text).not.toMatch(/as 0|#N\/A/u);
  });

  it("has a chart that ao writes over #N/A join its empty cells, so that its line falls to 0 in LibreOffice neither", async () => {
    const na: XCell = { f: "NA()", v: { error: "#N/A" } };
    const drew = async (...at: readonly (readonly [number, XCell])[]): Promise<string | undefined> => {
      const file = log(words(...at));
      await drawn(file, LINE);
      const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
      const chart = opened.ok ? partXml(opened.doc, "/xl/charts/chart1.xml") : undefined;
      return chart?.ok === true ? /dispBlanksAs val="(\w+)"/u.exec(chart.xml.text)?.[1] : undefined;
    };
    expect(await drew([3, na])).toBe("span");
    expect(await drew([3, na], [5, {}])).toBe("gap");
    expect(await drew([3, {}])).toBe("gap");
  });

  it("is named where a change put words in the cells of a chart that stood, and not for cells left empty", async () => {
    const file = log(LEVELS);
    expect(zeros(await drawn(file, LINE))).toEqual([]);
    const old = copied(file, "Log as it was.xlsx");
    await runAo(["open", file], NO_RENDERER);
    const sheet = join(`${file}.ao`, "sheets/Log.md");
    writeFileSync(sheet, readFileSync(sheet, "utf8").replace("| 36", "| '36 cm"));
    const { text } = await runAo(["save", file], NO_RENDERER);
    expect(zeros(text), text).toHaveLength(1);
    expect(zeros(text)[0]).toContain("store it as a number, the unit in the heading or the number format");
    expect(await checked(file, old)).toHaveLength(1);
    expect(zeros(await drawn(log(LEVELS.map((c, k) => (k === 3 ? {} : c))), LINE))).toEqual([]);
  });
});
