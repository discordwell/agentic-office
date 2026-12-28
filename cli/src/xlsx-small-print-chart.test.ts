// A chart to the right of a table widens the page a sheet is fitted to, so all of it prints small. The receipt says that
// the chart does it and gives the place under the table where it prints whole, and no set-up it gives cuts a chart
// between two pages. Each case writes the receipt's own words and holds the saved file to what they promised.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { printEstimate, type PrintEstimate } from "@agentic-office/service/core/printing";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const FITTED = "frozen at A4 · prints row 3 atop each page · A4 · landscape · one page wide";
const edit = (file: string, path: string, f: (text: string) => string): void => {
  const p = join(`${file}.ao`, path);
  writeFileSync(p, f(readFileSync(p, "utf8")));
};

async function save(file: string): Promise<string> {
  const said = await runAo(["save", file], NO_RENDERER);
  expect({ exit: said.exit, text: said.text }).toMatchObject({ exit: 0 });
  return said.text;
}

interface Laid {
  readonly cols: number;
  readonly rows: number;
  /** Where the line chart of the table's last column stands. */
  readonly at: string;
  readonly setup?: string;
}

/** A new workbook, Sheet1: loads by pier, a heading row 3 and `rows` rows of `cols` columns under it, and one chart. */
async function loads({ cols, rows, at, setup = FITTED }: Laid): Promise<{ file: string; text: string }> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Loads.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const letter = (k: number): string => (k < 26 ? "" : "A") + String.fromCharCode(65 + (k % 26));
  const [last, end] = [letter(cols - 1), rows + 3];
  const row = (first: string, f: (k: number) => string): string => [first, ...Array.from({ length: cols - 1 }, (_, k) => f(k + 1))].join(" | ");
  const lines = Array.from({ length: rows }, (_, k) => `${k + 4} | ${row(`Week ${k + 1}`, (c) => String(((k * 7 + c * 13) % 60) + 20))}`);
  writeFileSync(
    join(`${file}.ao`, "sheets", "Sheet1.md"),
    `A1: Loads by pier\n## A3:${last}${end}: a row a line\n3 | ${row("Week", (c) => `Pier ${c}`)}\n${lines.join("\n")}\n`,
  );
  edit(file, "book.md", (t) => t.replace(/^1\. Sheet1.*$/mu, `1. Sheet1 · ${setup}`));
  edit(file, "format.md", (t) => `${t.trimEnd()}\n## Sheet1\nwidths: A 20 · B:${last} 13\nA3:${last}3: bold\n`);
  const chart = `chart: line "Loads at the last pier" · at ${at} · categories A4:A${end} · series ${last}4:${last}${end} named ${last}3`;
  edit(file, "charts.md", (t) => `${t.replace("(no charts)", "").trimEnd()}\n## Sheet1\n${chart}\n`);
  return { file, text: await save(file) };
}

/** Writes what a line of the receipt gives: a chart's `at`, and words of the sheet's line in book.md, new, in place of others or taken off. */
function follow(file: string, line: string): void {
  const at = /`at ([A-Z]+\d+:[A-Z]+\d+)` on chart 1's line in charts\.md/u.exec(line)?.[1];
  if (at !== undefined) edit(file, "charts.md", (t) => t.replace(/^(chart.*? · at )[A-Z]+\d+:[A-Z]+\d+/mu, `$1${at}`));
  const [, words = "", instead, off] = /`( · [^`]+)`(?: in place of `( · [^`]+)`|( taken off))?/u.exec(line) ?? [];
  const now = (l: string): string => (off !== undefined ? l.replace(words, "") : instead === undefined ? `${l}${words}` : l.replace(instead, words));
  edit(file, "book.md", (t) => t.replace(/^1\. Sheet1.*$/mu, now));
}

function printed(file: string): PrintEstimate {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const [s] = m.model.sheets;
  if (s === undefined) throw new Error("no sheet");
  return printEstimate(m.model, s);
}

const flag = (text: string): string => /^- ⚑ .* prints too small to read.*$/mu.exec(text)?.[0] ?? "";
const promised = (line: string): number => Number(/at about (\d+)%$/u.exec(line)?.[1]);

/** The chart prints on one page, across and down. */
function expectWhole(e: PrintEstimate): void {
  expect(e.charts.map((c) => [c.pages.length, c.down.length])).toEqual([[1, 1]]);
}

describe("a sheet one page wide that prints small", () => {
  it("for a chart right of its table is told so, with the chart's place under the table", async () => {
    const { file, text } = await loads({ cols: 12, rows: 32, at: "N4:V22" });
    const line = flag(text);
    expect(line, text).toContain("chart 1 at N4:V22, past the last column of its cells, L, sets its width");
    expect(line).toMatch(/`at A37:[A-L]\d+` on chart 1's line in charts\.md/u);
    expect(line).not.toContain("prints column A at the left of each page");
    follow(file, line);
    expect(flag(await save(file))).toBe("");
    const e = printed(file);
    expect(e).toMatchObject({ scale: promised(line), across: [{ first: 1, last: 12 }] });
    expect(e.scale).toBeGreaterThanOrEqual(60);
    expectWhole(e);
  });

  it("has a chart the file held start on a page of its own where the table's last page has no room for it", async () => {
    const { file } = await loads({ cols: 12, rows: 84, at: "N4:V22", setup: "frozen at A4 · A4 · landscape" });
    expect((await runAo(["close", file], NO_RENDERER)).exit).toBe(0);
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    edit(file, "book.md", (t) => t.replace(/^1\. Sheet1.*$/mu, `1. Sheet1 · ${FITTED}`));
    const line = flag(await save(file));
    expect(line).toContain("sets its width");
    follow(file, line);
    expect(flag(await save(file))).toBe("");
    const e = printed(file);
    expect(e.scale).toBe(promised(line));
    expectWhole(e);
  });

  it("for its many columns prints on several pages across with the chart whole on the first", async () => {
    const { file, text } = await loads({ cols: 30, rows: 20, at: "AF4:AN22" });
    const line = flag(text);
    expect(line, text).toContain("its 30 columns set its width, and chart 1 at AF4:AN22 adds to it");
    expect(line).toContain("` · prints column A at the left of each page` in place of ` · one page wide`");
    follow(file, line);
    await save(file);
    const e = printed(file);
    expect(e.across.length).toBe(Number(/it prints (\d+) pages across/u.exec(line)?.[1]));
    expectWhole(e);
  });
});

it("a sheet one page tall is given more pages with its chart whole on one of them", async () => {
  const { file, text } = await loads({ cols: 5, rows: 120, at: "G45:I63", setup: "prints row 3 atop each page · A4 · one page wide · one page tall" });
  const line = flag(text);
  expect(line, text).toMatch(/` · one page tall` taken off its line in book\.md and `at [A-Z]+\d+:[A-Z]+\d+` on chart 1's line in charts\.md, it prints \d pages tall/u);
  follow(file, line);
  expect(flag(await save(file))).toBe("");
  const e = printed(file);
  expect(e.scale).toBe(promised(line));
  expectWhole(e);
});

it("a sheet printed at its own size is given a set-up with its chart whole too", async () => {
  const { file, text } = await loads({ cols: 12, rows: 32, at: "N4:V22", setup: "frozen at A4 · prints row 3 atop each page · A4 · landscape" });
  const line = text.split("\n").find((l) => l.includes("prints its rows across")) ?? "";
  expect(line, text).toContain("on chart 1's line in charts.md");
  follow(file, line);
  await save(file);
  expectWhole(printed(file));
});
