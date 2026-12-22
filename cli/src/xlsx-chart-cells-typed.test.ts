// The cells of a new chart's line in the ways people give them: values by categories, one block, whole columns, a
// column by its heading, a range over several series. Each draws the same cells; a heading in a range is its series'
// name. A line that names no cells is answered with the whole line to write, in this sheet's cells, and no refusal of a
// chart is in the words of a program.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { chartXmlOf } from "./testing/chart-xml.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const ao = (...args: string[]) => runAo(args, { PATH: "" });
const path = (file: string): string => join(`${file}.ao`, "charts.md");
const WEEKS = [["Potting", 34, 3], ["Turning", 58, 5], ["Glazing", 21, 2], ["Firing", 47, 8]] as const;

/** Sheet "Studio": a title, then the hours and breakages of four benches, in A2:C6, and a total. */
async function studio(): Promise<string> {
  const s = new XSheet("Studio");
  s.line(1, 1, [{ v: "Hours at the benches" }]);
  s.line(2, 1, [{ v: "Bench" }, { v: "Hours" }, { v: "Broken" }]);
  WEEKS.forEach((r, i) => s.line(i + 3, 1, r.map((v) => ({ v }))));
  s.line(7, 1, [{ v: "Total" }, { f: "SUM(B3:B6)", v: 160 }, { f: "SUM(C3:C6)", v: 18 }]);
  const file = bookFile("Studio.xlsx", [s]);
  await ao("open", file);
  return file;
}

async function typed(line: string): Promise<{ readonly file: string; readonly exit: number; readonly text: string; readonly line: string }> {
  const file = await studio();
  writeFileSync(path(file), `${readFileSync(path(file), "utf8").trimEnd()}\n## Studio\n${line}\n`);
  const s = await ao("save", file);
  return { file, exit: s.exit, text: s.text, line: /^chart.*$/mu.exec(readFileSync(path(file), "utf8"))?.[0] ?? "" };
}
const plain = (line: string): string => line.replaceAll("Studio!", "").replace(/ · at [A-Z]+\d+:[A-Z]+\d+/u, "");

const ONE = 'categories A3:A6 · series B3:B6 named B2';
const BOTH = `${ONE} · series C3:C6 named C2`;

describe("a new chart's cells", () => {
  it.each([
    ['column "Benches" · of B3:B6 by A3:A6', 'column "Benches" · categories A3:A6 · series B3:B6'],
    ['column of B2:B6 by A2:A6 · title "Benches"', `column "Benches" · ${ONE}`],
    ['column "Benches" of B2:B6 by A2:A6', `column "Benches" · ${ONE}`],
    ['column "Benches" from A2:C6', `column "Benches" · ${BOTH}`],
    ['column "Benches" · data: A2:C6', `column "Benches" · ${BOTH}`],
    ['column "Benches" · A2:B6', `column "Benches" · ${ONE}`],
    ['column "Benches" · values B2:B6 · x A2:A6', `column "Benches" · ${ONE}`],
    ['column "Benches" · categories A2:A6 · series B2:B6', `column "Benches" · ${ONE}`],
    ['column "Benches" · categories A3:A6 · series B2:B6', `column "Benches" · ${ONE}`],
    ['column "Benches" · categories A3:A6 · series B3:C6 named B2:C2', `column "Benches" · ${BOTH}`],
    ['column "Benches" · categories A3:A6 · series B3:B6, C3:C6', 'column "Benches" · categories A3:A6 · series B3:B6 · series C3:C6 · gridlines none'],
    ['column "Benches" · categories A3:A6 · series B3:B6 named B2, C3:C6 named C2', `column "Benches" · ${BOTH}`],
    ['column "Benches" · categories A:A · series B:B', `column "Benches" · ${ONE}`],
    ['column "Benches" · categories A3-A6 · series B3 to B6 named Hours a week', 'column "Benches" · categories A3:A6 · series B3:B6 named "Hours a week"'],
    ['column "Benches" · categories A3:A6 · series B3:B6 named Q1', 'column "Benches" · categories A3:A6 · series B3:B6 named "Q1"'],
    ['column "Benches" · categories Bench · series Hours', `column "Benches" · ${ONE}`],
    [`column chart "Benches" · ${ONE}`, `column "Benches" · ${ONE}`],
    [`stacked column "Benches" · ${BOTH}`, `column "Benches" · ${BOTH} · stacked`],
    [`column "Benches" stacked · ${BOTH}`, `column "Benches" · ${BOTH} · stacked`],
    [`column · ${ONE}`, `column untitled · ${ONE}`],
  ])("%s", async (line, now) => {
    const s = await typed(`chart: ${line}`);
    expect(s.exit, s.text).toBe(0);
    const got = plain(s.line).replace(/ · (?:gridlines none|legend \w+)/gu, "");
    expect(got).toBe(`chart 1: ${now.replace(" · gridlines none", "")}`);
  });

  it("draws no point for a heading in its range, and the receipt says whose name it is", async () => {
    const s = await typed('chart: column "Benches" · categories A2:A6 · series B2:B6');
    const xml = chartXmlOf(s.file);
    expect(/<c:cat>.*?<\/c:cat>/su.exec(xml)?.[0].match(/<c:v>[^<]*/gu)).toEqual(WEEKS.map((r) => `<c:v>${r[0]}`));
    expect(/<c:val>.*?<\/c:val>/su.exec(xml)?.[0].match(/<c:v>[^<]*/gu)).toEqual(WEEKS.map((r) => `<c:v>${r[1]}`));
    expect(s.text).toContain('Studio chart 1 "Benches" draws B3:B6 by A3:A6: the heading in B2 is its series\' name, not a point');
  });

  it("are the list's rows of whole columns, with neither its title nor its total, and the receipt says which", async () => {
    const s = await typed('chart: column "Benches" · categories A:A · series B:B');
    expect(s.text).toContain('Studio chart 1 "Benches" draws B3:B6 by A3:A6: the rows of the list in the whole columns given');
  });

  it("that run far past the last value are drawn, and the receipt says where they end", async () => {
    const s = await typed('chart: line "Benches" · categories A3:A150000 · series C3:C150000 named C2');
    expect(s.exit, s.text).toBe(0);
    expect(s.text).toContain('Studio chart 1 "Benches" is empty past row 7, where its values end');
    expect(s.text).toContain("`series C3:C7`");
  });

  it("keep a word that stands for a missing first value as a point", async () => {
    const file = await studio();
    writeFileSync(join(`${file}.ao`, "sheets/Studio.md"), readFileSync(join(`${file}.ao`, "sheets/Studio.md"), "utf8").replace("3 | Potting | 34 |", "3 | Potting | 'n/a |"));
    writeFileSync(path(file), `${readFileSync(path(file), "utf8").trimEnd()}\n## Studio\nchart: column "Benches" · ${ONE}\n`);
    expect((await ao("save", file)).exit).toBe(0);
    expect(plain(/^chart 1.*$/mu.exec(readFileSync(path(file), "utf8"))?.[0] ?? "")).toContain(ONE);
  });
});

describe("a chart line that cannot be drawn", () => {
  it.each([
    ['column "Broken pots" · at E2:K16', `the line has no series, the cells whose values the chart draws: write \`chart: column "Broken pots" · at E2:K16 · categories A3:A6 · series C3:C6 named C2\``],
    ["column", `write \`chart: column untitled · ${ONE}\``],
    ['column "Benches" · categories A4:A6', 'write `chart: column "Benches" · categories A4:A6 · series B3:B6 named B2`'],
    ['scatter "Benches" · series C3:C6', 'a scatter has categories, the cells of its x values, and the line names none: write `chart: scatter "Benches" · categories B3:B6 · series C3:C6`'],
    [`column "Benches" · ${ONE} · at`, "`at` has nothing after it: write `at H2:N18`, or leave the part out"],
    ['column "Benches" · categories A3:A6 · series', "`series` has nothing after it: write `series B2:B9 named B1`"],
    ['column "Benches" · categories A3:A6 · series B3:B6 named', 'says no name: write its cell, `named B1`, or its words, `named "Sales"`'],
    [`"Benches" · ${ONE}`, 'names its kind before its title: write `chart: column "Benches"`'],
    [`column "Benches" · categories A3:A6 · series B3:C6 named B2`, "is 2 series, one a column: name them by as many cells, as `series B3:C6 named B2:C2`"],
    [`column "Benches" · categories A3:A6${' · series B3:B6 named "Again"'.repeat(21)}`, "a chart takes 20 series, and this line gives 21"],
  ])("%s says what to write", async (line, said) => {
    const s = await typed(`chart: ${line}`);
    expect(s.exit).toBe(1);
    expect(s.text).toContain(said);
    expect(s.text).not.toMatch(/Too (?:small|big)|expected (?:array|string)|[<>]=/u);
  });
});
