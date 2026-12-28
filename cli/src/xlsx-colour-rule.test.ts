// A `conditional` line in format.md with words of its own makes a colour rule, as ECMA-376 gives cfRule and as Excel
// writes one: a look on the cells that pass a test, a colour scale or a data bar, in the order of the lines. The
// receipt says which cells it colours in the saved file, which of those are only empty, and which other rules stand
// on them. A standing rule's line with other words changes that rule where it stands.
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { copied, removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const FORMAT = (file: string): string => join(`${file}.ao`, "format.md");
const SHEET = (file: string): string => join(`${file}.ao`, "sheets", "Sheet1.md");
const save = (file: string) => runAo(["save", file], NO_RENDERER);

function change(path: string, how: (text: string) => string): void {
  const was = readFileSync(path, "utf8");
  const now = how(was);
  expect(now).not.toBe(was);
  writeFileSync(path, now);
}
/** format.md's lines added first under the sheet's heading. */
const add = (file: string, ...lines: readonly string[]): void =>
  change(FORMAT(file), (t) => t.replace(/^## Sheet1$/mu, `## Sheet1\n${lines.join("\n")}`));

/** Kilns by row: when each was due a check, its heat, its state; row 5 has no date and H1 a limit. */
const CELLS = [
  ["Kiln", "Check", "Heat", "State"],
  ["Tall", "2020-03-02", "940", "Done"],
  ["Squat", "2020-05-09", "1180", "Waiting"],
  ["Round", "2090-01-01", "1020", "Done"],
  ["Raku", "", "700", "Waiting long"],
];

async function kilns(...rules: readonly string[]): Promise<string> {
  const file = written("Kilns.xlsx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const cells = CELLS.flatMap((row, r) =>
    row.flatMap((v, c) => (v === "" ? [] : [`${"ABCD"[c]}${r + 1}: ${v}`])),
  );
  writeFileSync(SHEET(file), `${readFileSync(SHEET(file), "utf8").trimEnd()}\n${cells.join("\n")}\nH1: 1000\n`);
  if (rules.length > 0) add(file, ...rules);
  expect((await save(file)).exit).toBe(0);
  return file;
}

const partOf = (file: string, path: string): string => {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const read = partXml(opened.doc, path);
  return read?.ok === true ? read.xml.text : "";
};
/** Each rule of the sheet, "B2:B5 2 <cfRule …>…", in the file's order. */
const rulesOf = (file: string): string[] =>
  [...partOf(file, "/xl/worksheets/sheet1.xml").matchAll(/<conditionalFormatting sqref="([^"]*)">(.*?)<\/conditionalFormatting>/gsu)].map(
    (m) => `${m[1]} ${m[2]}`,
  );
const looksOf = (file: string): string =>
  /<dxfs.*<\/dxfs>/su.exec(partOf(file, "/xl/styles.xml"))?.[0] ?? "";

/** The sheet's rule lines in format.md of a copy opened afresh. */
async function linesOf(file: string): Promise<string[]> {
  const copy = copied(file, "Copy.xlsx");
  await runAo(["open", copy], NO_RENDERER);
  return readFileSync(FORMAT(copy), "utf8").match(/^conditional .*$/gmu) ?? [];
}

describe("a new colour rule's line in format.md", () => {
  it("colours the cells a formula of the first cell passes, in Excel's pale red with dark red text", async () => {
    const file = await kilns();
    add(file, "conditional B2:B5: red when B2<TODAY()");
    const { exit, text } = await save(file);
    expect(exit).toBe(0);
    expect(rulesOf(file)).toEqual([
      'B2:B5 <cfRule type="expression" dxfId="0" priority="1"><formula>B2&lt;TODAY()</formula></cfRule>',
    ]);
    expect(looksOf(file)).toContain('<bgColor rgb="FFFFC7CE"/>');
    expect(looksOf(file)).toContain('<color rgb="FF9C0006"/>');
    expect(await linesOf(file)).toEqual([
      "conditional B2:B5: light red fill, dark red font when B2<TODAY()",
    ]);
    expect(text).toContain("the new colour rule on Sheet1!B2:B5 colours 3 of its 4 cells now: B2, B3 and B5");
    expect(text).toContain('1 of them is empty, and an empty cell counts as 0: `when AND(B2<>"",B2<TODAY())` leaves it out');
  });

  it("takes a value, a text, a rank, a scale and a bar in the words it shows them in", async () => {
    const file = await kilns(
      'conditional D2:D5: green when value = "Done"',
      'conditional D2:D5: fill DDEBF7, bold when text contains "wait"',
      "conditional C2:C5: yellow fill when top 2",
      "conditional C2:C5: colour scale",
      "conditional C2:C5: data bar",
    );
    expect(rulesOf(file).map((r) => /type="(\w+)".*?priority="(\d)"/u.exec(r)?.slice(1).join(" "))).toEqual([
      "cellIs 1",
      "containsText 2",
      "top10 3",
      "colorScale 4",
      "dataBar 5",
    ]);
    const lines = await linesOf(file);
    expect(lines).toEqual([
      'conditional D2:D5: light green fill, dark green font when value = "Done"',
      'conditional D2:D5: light blue fill, bold when text contains "wait"',
      "conditional C2:C5: light yellow fill when top 2",
      "conditional C2:C5: colour scale",
      "conditional C2:C5: data bar",
    ]);
  });

  it("counts the values the same save writes, and the rows a rule colours whole", async () => {
    const file = await kilns();
    change(SHEET(file), (t) => t.replace(/^(3 \| Squat .*)Waiting$/mu, "$1Done"));
    add(file, 'conditional A2:D5: green when $D2="Done"');
    const { exit, text } = await save(file);
    expect(exit).toBe(0);
    expect(text).toContain("the new colour rule on Sheet1!A2:D5 colours 3 of its 4 rows now: 2, 3 and 4");
  });

  it("goes before the rules whose lines stand under it and after those above, and says so", async () => {
    const file = await kilns("conditional C2:C5: red when value > 900", "conditional D2:D5: bold when duplicate values");
    change(FORMAT(file), (t) => t.replace(/^(conditional D2:D5: .*)$/mu, "conditional C2:C5: green when value > 1100\n$1"));
    const { exit, text } = await save(file);
    expect(exit).toBe(0);
    expect((await linesOf(file)).map((l) => l.replace(/^conditional (\S+) .* when /u, "$1 "))).toEqual([
      "C2:C5: value > 900",
      "C2:C5: value > 1100",
      "D2:D5: duplicate values",
    ]);
    expect(rulesOf(file).map((r) => /priority="(\d)"/u.exec(r)?.[1])).toEqual(["1", "3", "2"]);
    expect(text).toContain(
      "on the same cells stand `light red fill, dark red font when value > 900` on C2:C5, which goes before it: where two hold, the colour of the first shows",
    );
  });

  it("holds every row against the one cell that has a limit, as Excel's own box writes it", async () => {
    const file = await kilns();
    add(file, "conditional C2:C5: red when value > H1");
    const { text } = await save(file);
    expect(rulesOf(file)[0]).toContain("<formula>$H$1</formula>");
    expect(text).toContain("colours 2 of its 4 cells now: C3 and C4; every row is held against $H$1");
  });

  it("says that a cell its test reads is empty", async () => {
    const file = await kilns();
    add(file, "conditional C2:C5: red when value > J1");
    expect((await save(file)).text).toContain("colours all 4 of its cells now; J1, which its test reads, is empty and counts as 0");
  });

  it("is a rule of its own where it has a standing rule's words on another column", async () => {
    const file = await kilns("conditional B2:B5: red when B2<DATE(2030,1,1)");
    change(FORMAT(file), (t) =>
      t.replace(/^(conditional )B2:B5(: .*)$/mu, "$1B2:B5$2\n$1A2:A5$2"),
    );
    const { exit } = await save(file);
    expect(exit).toBe(0);
    const formulas = rulesOf(file).map((r) => r.replace(/ .*<formula>(.*)<\/formula>.*/u, " $1"));
    expect(formulas).toEqual(["B2:B5 B2&lt;DATE(2030,1,1)", "A2:A5 B2&lt;DATE(2030,1,1)"]);
  });

  it("stands on its own cells after a save that also puts in a row among them and a column before them", async () => {
    const file = await kilns();
    add(file, "conditional C2:C5: red when C2>1000");
    const row = "insert 1 row after 2\nA3: Small\nC3: 1300";
    change(SHEET(file), (t) => t.replace(/^(2 \| Tall .*)$/mu, `$1\n${row}\ninsert 1 column after A`));
    const { exit, text } = await save(file);
    expect(text).not.toContain("Not written");
    expect(exit).toBe(0);
    expect(rulesOf(file)).toEqual([
      'D2:D6 <cfRule type="expression" dxfId="0" priority="1"><formula>D2&gt;1000</formula></cfRule>',
    ]);
    expect(text).toContain("the new colour rule on Sheet1!D2:D6 colours 3 of its 5 cells now: D3, D4 and D5");
  });

  it.each([
    ["shiny when value > 5", /"shiny" is no look of a rule: write `red`, `yellow` or `green`/u],
    ["red", /a colour rule says its look and when it holds: `red when B2<TODAY\(\)`/u],
    ["red when the check is late", /"the check is late" is no test ao or Excel reads: `red when B2<TODAY\(\)`/u],
    ["red when Waiting", /`when value = "Waiting"` marks the cells that say it/u],
    ["red when C2>Sheet2!A1", /no sheet Sheet2/u],
    ["icon set", /no line makes an icon set: `colour scale` or `data bar`/u],
  ])("with the words %s is refused with what to write", async (words, why) => {
    const file = await kilns();
    add(file, `conditional C2:C5: ${words}`);
    const { exit, text } = await save(file);
    expect(exit).toBe(1);
    expect(text).toMatch(why);
    expect(rulesOf(file)).toEqual([]);
  });
});

describe("a standing rule's line with other words", () => {
  it("changes that rule where it stands, its order and its look kept", async () => {
    const file = await kilns("conditional C2:C5: red when value > 900", "conditional C2:C5: bold when value > 100");
    change(FORMAT(file), (t) => t.replace("value > 900", "value > 1100"));
    const { exit, text } = await save(file);
    expect(exit).toBe(0);
    expect(rulesOf(file)).toEqual([
      'C2:C5 <cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>1100</formula></cfRule>',
      'C2:C5 <cfRule type="cellIs" dxfId="1" priority="2" operator="greaterThan"><formula>100</formula></cfRule>',
    ]);
    expect(text).toContain("the changed colour rule on Sheet1!C2:C5 colours 1 of its 4 cells now: C3");
  });
});
