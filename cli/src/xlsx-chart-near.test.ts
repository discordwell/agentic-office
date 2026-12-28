// A chart to the right of a long table makes its sheet print small, and under the table a reader of its top does not
// come upon it. The receipt gives a place beside the table where the sheet then still reads, else a sheet of the
// chart's own; what it gives, written as it says, makes the sheet read with the chart whole.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { printEstimate, type PrintEstimate } from "@agentic-office/service/core/printing";
import type { SheetModel } from "@agentic-office/service/core/sml";
import { formatA1 } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { drawing } from "./testing/toc.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const edit = (file: string, path: string, f: (text: string) => string): void => {
  const p = join(`${file}.ao`, path);
  writeFileSync(p, f(readFileSync(p, "utf8")));
};

async function save(file: string): Promise<string> {
  const said = await runAo(["save", file], NO_RENDERER);
  expect({ exit: said.exit, text: said.text }).toMatchObject({ exit: 0 });
  return said.text;
}

const letter = (k: number): string => String.fromCharCode(65 + k);

/** A new workbook, Sheet1: `rows` rows of `cols` columns under a heading row 3, a line chart of the last column at `at`. */
async function hauls(cols: number, rows: number, at: string, setup: string): Promise<{ file: string; text: string }> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Hauls.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const [last, end] = [letter(cols - 1), rows + 3];
  const row = (first: string, f: (k: number) => string): string => [first, ...Array.from({ length: cols - 1 }, (_, k) => f(k + 1))].join(" | ");
  const lines = Array.from({ length: rows }, (_, k) => `${k + 4} | ${row(`Spool ${k + 1}`, (c) => String(((k * 7 + c * 13) % 60) + 20))}`);
  const table = `A1: Hauls by grapnel\n## A3:${last}${end}: a row a line\n3 | ${row("Spool", (c) => `Grapnel ${c}`)}\n${lines.join("\n")}\n`;
  writeFileSync(join(`${file}.ao`, "sheets", "Sheet1.md"), table);
  edit(file, "book.md", (t) => t.replace(/^1\. Sheet1.*$/mu, `1. Sheet1 · ${setup}`));
  edit(file, "format.md", (t) => `${t.trimEnd()}\n## Sheet1\nwidths: A 14 · B:${last} 11\n`);
  const chart = `chart: line "Last grapnel" · at ${at} · categories A4:A${end} · series ${last}4:${last}${end} named ${last}3`;
  edit(file, "charts.md", (t) => `${t.replace("(no charts)", "").trimEnd()}\n## Sheet1\n${chart}\n`);
  return { file, text: await save(file) };
}

function sheetsOf(file: string): { name: string; charts: SheetModel["charts"]; print: PrintEstimate }[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  return m.model.sheets.map((s) => ({ name: s.name, charts: s.charts, print: printEstimate(m.model, s) }));
}

const whole = (e: PrintEstimate): number[][] => e.charts.map((c) => [c.pages.length, c.down.length]);
const flag = (text: string): string => /⚑ .* prints too small to read.*$/mu.exec(text)?.[0] ?? "";

it("stays beside a table of 60 rows, next to it and with the page turned", async () => {
  const { file, text } = await hauls(7, 60, "K4:S22", "A4 · one page wide");
  const line = flag(text);
  expect(line, text).toContain("with `at I4:Q22` on chart 1's line in charts.md and ` · landscape` on its line in book.md, it prints at about");
  edit(file, "charts.md", (t) => t.replace("K4:S22", "I4:Q22"));
  edit(file, "book.md", (t) => t.replace(/^1\. Sheet1.*$/mu, "$& · landscape"));
  expect(flag(await save(file))).toBe("");
  const [s] = sheetsOf(file);
  expect(s?.print.scale).toBe(Number(/at about (\d+)%$/u.exec(line)?.[1]));
  expect(s?.print.scale).toBeGreaterThanOrEqual(70);
  expect(s === undefined ? null : whole(s.print)).toEqual([[1, 1]]);
});

const WIDE = "prints row 3 atop each page · A4 · landscape · one page wide";

it("goes on a sheet of its own where a table of 84 rows is too wide for a chart beside it", async () => {
  const { file, text } = await hauls(12, 84, "N4:V22", WIDE);
  const line = flag(text);
  expect(line, text).toContain(
    "with chart 1 on a sheet of its own (the line `2. Chart` in book.md, and its line in charts.md moved under `## Chart` with `chart:` for `chart 1:` and `at A1:I19`), it prints at about",
  );
  edit(file, "book.md", (t) => t.replace(/^1\. Sheet1.*$/mu, "$&\n2. Chart"));
  edit(file, "charts.md", (t) => t.replace(/^chart 1: (.*) at N4:V22/mu, "## Chart\nchart: $1 at A1:I19"));
  expect(flag(await save(file))).toBe("");
  const [table, own] = sheetsOf(file);
  expect([table?.charts.length, own?.name, own?.charts.length]).toEqual([0, "Chart", 1]);
  expect(own?.charts[0]?.series[0]?.values).toMatch(/^Sheet1!\$?L\$?4:\$?L\$?87$/u);
  expect(table?.print.scale).toBe(Number(/at about (\d+)%$/u.exec(line)?.[1]));
  expect(own === undefined ? null : whole(own.print)).toEqual([[1, 1]]);
});

it("names a sheet no other has, and gives both charts their places on it", async () => {
  const { file } = await hauls(12, 84, "N4:V22", "A4 · landscape");
  edit(file, "book.md", (t) => t.replace(/^1\. Sheet1.*$/mu, `1. Sheet1 · ${WIDE}\n2. charts`));
  edit(file, "charts.md", (t) => t.replace(/^chart 1: (.*) at N4:V22(.*)$/mu, "$&\nchart: $1 at N24:V42$2"));
  expect(flag(await save(file))).toContain(
    "with charts 1 and 2 on a sheet of their own (the line `3. Charts 2` in book.md, and their lines in charts.md moved under `## Charts 2` with `chart:` for each one's number and `at A1:I19` and `at A21:I39`)",
  );
});

it("goes under the table where the file held the chart before, as its look is not all in its line", async () => {
  const { file } = await hauls(12, 84, "N4:V22", "A4 · landscape");
  await runAo(["close", file], NO_RENDERER);
  await runAo(["open", file], NO_RENDERER);
  edit(file, "book.md", (t) => t.replace(/^1\. Sheet1.*$/mu, `1. Sheet1 · ${WIDE}`));
  const line = flag(await save(file));
  expect(line).toMatch(/with `at A\d+:[A-L]\d+` on chart 1's line in charts\.md, it prints/u);
  expect(line).not.toContain("a sheet of its own");
});

it("is given the same place by a look as by the save", async () => {
  const { file, text } = await hauls(12, 84, "N4:V22", WIDE);
  const look = await runAo(["look", file], drawing([["Spool"]]));
  expect(flag(look.text)).toBe(flag(text));
  expect(flag(look.text)).toContain("on a sheet of its own");
});

it("keeps its columns where only a page's end cuts it, moved up onto the page it starts on", async () => {
  const { file, text } = await hauls(5, 120, "G45:I63", "prints row 3 atop each page · A4 · one page wide · one page tall");
  const line = flag(text);
  const at = /with ` · one page tall` taken off its line in book\.md and `at (G\d+:I\d+)` on chart 1's line in charts\.md/u.exec(line)?.[1];
  expect(at, line).toBeDefined();
  edit(file, "charts.md", (t) => t.replace("G45:I63", at ?? ""));
  edit(file, "book.md", (t) => t.replace(" · one page tall", ""));
  expect(flag(await save(file))).toBe("");
  const [s] = sheetsOf(file);
  expect(s === undefined ? null : whole(s.print)).toEqual([[1, 1]]);
  expect(s?.print.charts[0]?.down).toEqual([1]);
  expect(s?.charts[0]?.at == null ? "" : formatA1(s.charts[0].at, null)).toBe(at);
});
