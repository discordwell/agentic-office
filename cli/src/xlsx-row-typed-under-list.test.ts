// A row typed with its number right under a list's last row is a row of the list: the table, the names, the totals, the
// rules and the chart that end there take it, as they take a `+ |` line's, and a formula column goes on into it. A row
// that is none of the list's, a total, a note, one past a gap or another table's header, stays outside, and the receipt
// says in one line what leaves it out.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { formatA1 } from "@agentic-office/types";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const HEADS = [5, 4, 6, 3, 2, 4, 1, 2];
const RATES = [20, 22, 18, 16, 19, 17, 15, 14];
const COST = HEADS.reduce((sum, h, i) => sum + h * (RATES[i] ?? 0), 0);

const at = (file: string, path: string): string => join(`${file}.ao`, path);
const append = (file: string, path: string, lines: readonly string[]): void =>
  writeFileSync(at(file, path), `${readFileSync(at(file, path), "utf8").trimEnd()}\n${lines.join("\n")}\n`);

/**
 * Sheet "Teams": heads, rates and costs of eight teams in rows 2 to 9, with a rule, a list of allowed values, names and
 * a print area that end in row 9, as table Crew or plain; sheet "Sums" reads them, and charts them.
 */
async function teams(table: boolean, more: (s: XSheet) => void = () => {}): Promise<string> {
  const s = new XSheet("Teams");
  s.line(1, 1, [{ v: "Team" }, { v: "Heads" }, { v: "Rate" }, { v: "Cost" }]);
  HEADS.forEach((h, i) => {
    const [r, rate] = [i + 2, RATES[i] ?? 0];
    s.line(r, 1, [{ v: `Team ${"ABCDEFGH"[i]}` }, { v: h }, { v: rate }, { f: `B${r}*C${r}`, v: h * rate }]);
  });
  s.validations.push({ sqref: "C2:C9", type: "whole", formula1: "10", formula2: "40" });
  more(s);
  const sums = new XSheet("Sums");
  const line = (r: number, label: string, f: string, v: number): void => sums.line(r, 1, [{ v: label }, { f, v }]);
  line(1, "Heads by name", "SUM(Heads)", 27);
  line(2, "Heads by range", "SUM(Teams!$B$2:$B$9)", 27);
  line(3, "Cost", "SUM(Teams!D2:D9)", COST);
  line(4, "Rate of Team A", 'VLOOKUP("Team A",Teams!A1:C9,3,FALSE)', 20);
  const names = [
    { name: "Heads", formula: "Teams!$B$2:$B$9" },
    { name: "Roll", formula: "Teams!$A$1:$D$9" },
  ];
  const file = written("Teams.xlsx", writeXlsx({ title: "Teams", sheets: [s, sums], names, date1904: false }));
  await runAo(["open", file], NO_RENDERER);
  const looks = readFileSync(at(file, "format.md"), "utf8");
  const rules = [
    "conditional B2:B9: bold when value > 5",
    ...(table ? ["A1:D9: table Crew"] : []),
  ];
  writeFileSync(at(file, "format.md"), looks.replace(/^## Teams$/mu, `## Teams\n${rules.join("\n")}`));
  append(file, "charts.md", [
    "",
    "## Sums",
    'chart: column "Heads" · at D2:J16 · categories Teams!A2:A9 · series Teams!B2:B9 named Teams!B1',
  ]);
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit, saved.text).toBe(0);
  return file;
}

/** `lines` put right under row 9's line of sheets/Teams.md, saved; the receipt, and a "To fix" part is no good. */
async function typed(file: string, ...lines: string[]): Promise<string> {
  const path = at(file, "sheets/Teams.md");
  const text = readFileSync(path, "utf8");
  expect(text).toMatch(/^9 \| Team H .*$/mu);
  writeFileSync(path, text.replace(/^(9 \| Team H .*)$/mu, `$1\n${lines.join("\n")}`));
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit, saved.text).toBe(0);
  return saved.text;
}

/** What of the saved file ends with the list, what the sums show, and Teams!D10. */
function ends(file: string): Record<string, unknown> {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const [t, s] = m.model.sheets;
  if (t === undefined || s === undefined) throw new Error("a sheet is gone");
  const shown = (r: number): number | null => {
    const v = s.cells.get(r, 2)?.cached;
    return v?.kind === "number" ? v.n : null;
  };
  return {
    tables: t.tables.map((x) => `${x.name} ${formatA1(x.range, null)}`),
    names: m.model.names.filter((n) => n.builtin === null).map((n) => `${n.name} ${n.formula}`),
    rule: t.conditional.flatMap((c) => c.at.map((a) => formatA1(a, null))),
    list: t.validations.flatMap((v) => v.at.map((a) => formatA1(a, null))),
    reads: [2, 3, 4].map((r) => s.cells.get(r, 2)?.formula?.stored),
    shown: [1, 2, 3].map(shown),
    chart: s.charts.flatMap((c) => c.series.map((x) => x.values)),
    cost: t.cells.get(10, 4)?.formula?.stored ?? null,
  };
}

const through = (last: number, table: boolean, shown: readonly number[]): Record<string, unknown> => ({
  tables: table ? [`Crew A1:D${last}`] : [],
  names: [`Heads Teams!$B$2:$B$${last}`, `Roll Teams!$A$1:$D$${last}`],
  rule: [`B2:B${last}`],
  list: [`C2:C${last}`],
  reads: [`SUM(Teams!$B$2:$B$${last})`, `SUM(Teams!D2:D${last})`, `VLOOKUP("Team A",Teams!A1:C${last},3,FALSE)`],
  shown,
  chart: [`Teams!$B$2:$B$${last}`],
  cost: last === 9 ? null : "B10*C10",
});

/** The receipt's lines on what a row stays outside of. */
const outside = (receipt: string): string[] => receipt.split("\n").filter((l) => / outside the (?:table|name)/u.test(l));

describe.each([
  { kind: "a table", table: true },
  { kind: "a plain list", table: false },
])("a row typed with its number right under $kind", ({ table }) => {
  it("joins all that ends with the list, and its formula column goes on", async () => {
    const file = await teams(table);
    const said = await typed(file, "10 | Yard | 2 | 15");
    expect(ends(file)).toEqual(through(10, table, [29, 29, COST + 30]));
    expect(outside(said)).toEqual([]);
    expect(said).toMatch(/^- Teams row 10 joined the list right above, A2:D9: .*\bname Heads to =Teams!\$B\$2:\$B\$10\b/mu);
    expect(said).toMatch(/^- Teams!D10 takes the formula of the column, =B10\*C10$/mu);
    expect(said).not.toMatch(/^Left empty|^New rows a formula leaves out/mu);
  });

  it("joins with a second one under it", async () => {
    const file = await teams(table);
    await typed(file, "10 | Yard | 2 | 15", "11 | Attic | 1 | 12");
    expect(ends(file)).toEqual(through(11, table, [30, 30, COST + 42]));
  });

  it("joins with its formula cell shown as `→`, as the rows above show theirs", async () => {
    const file = await teams(table);
    await typed(file, "10 | Yard | 2 | 15 | → 30", "11 | Attic | 1 | 12 | → 12");
    expect(ends(file)).toEqual(through(11, table, [30, 30, COST + 42]));
  });

  it("joins under a row put in by a `+ |` line", async () => {
    const file = await teams(table);
    await typed(file, "+ | Yard | 2 | 15", "10 | Attic | 1 | 12");
    expect(ends(file)).toMatchObject({ rule: ["B2:B11"], shown: [30, 30, COST + 42], cost: "B10*C10" });
  });

  it.each([
    { row: "10 | Total | =SUM(B2:B9) | | =SUM(D2:D9)", why: "as it totals them" },
    { row: "10 | Total | 27 | | 497", why: "as it totals them" },
    { row: "10 | Rates are per hour.", why: "as it fills A10 alone: to put it in, write it as a `+ |` line under row 9's" },
    { row: "10 | Site | Rooms | Floor", why: "as B10 holds words where the column holds figures: to put it in, " },
    { row: "11 | Yard | 2 | 15", why: "as row 10 above it is empty: to put it in, write it as row 10" },
  ])("stays outside where it is none of its rows, and the receipt says why: $row", async ({ row, why }) => {
    const file = await teams(table);
    const said = await typed(file, row);
    expect(ends(file)).toMatchObject({ ...through(9, table, [27, 27, COST]), cost: row.includes("SUM") ? "SUM(D2:D9)" : null });
    const lines = outside(said);
    expect(lines).toHaveLength(1);
    expect(lines[0]).toContain(why);
    expect(lines[0]).toContain(table ? "the table Crew (A1:D9) and the names Heads and Roll" : "the names Heads and Roll");
  });
});

it("a note under a row that joins stays outside the list as the row leaves it", async () => {
  const file = await teams(true);
  const said = await typed(file, "10 | Yard | 2 | 15", "11 | Rates are per hour.");
  expect(ends(file)).toEqual(through(10, true, [29, 29, COST + 30]));
  expect(outside(said)).toEqual([
    "- Teams row 11 is outside the table Crew (A1:D10) and the names Heads and Roll, which end in row 10, as it fills A11 alone: to put it in, write it as a `+ |` line under row 10's",
  ]);
});

it("a formula the same save writes over the rows above keeps what its line says", async () => {
  const file = await teams(true);
  append(file, "sheets/Sums.md", ["A6: Heads without the yard", "B6: =SUM(Teams!B2:B9)"]);
  await typed(file, "10 | Yard | 2 | 15");
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  expect(m.model.sheets[1]?.cells.get(6, 2)?.formula?.stored).toBe("SUM(Teams!B2:B9)");
  expect(ends(file)).toEqual(through(10, true, [29, 29, COST + 30]));
});

it("rows a formula of the same save reads apart from the list stay outside it", async () => {
  const file = await teams(true);
  append(file, "sheets/Sums.md", ["A6: New teams", "B6: =SUM(Teams!B10:B12)"]);
  const said = await typed(file, "10 | Yard | 2 | 15");
  expect(ends(file)).toMatchObject({ ...through(9, true, [27, 27, COST]) });
  expect(outside(said).join("\n")).toContain("as Sums!B6 reads B10:B12 on its own");
});

it("the table's line grown to the typed row in the same save asks for what the row does already", async () => {
  const file = await teams(true);
  const path = at(file, "format.md");
  writeFileSync(path, readFileSync(path, "utf8").replace(/^A1:D9: table Crew$/mu, "A1:D10: table Crew"));
  const said = await typed(file, "10 | Yard | 2 | 15");
  expect(ends(file)).toEqual(through(10, true, [29, 29, COST + 30]));
  expect(said).not.toMatch(/Not written/u);
});

it("a total under the list takes a row typed in the empty row above it", async () => {
  const file = await teams(false, (s) => s.line(11, 1, [{ v: "Total" }, { f: "SUM(B2:B9)", v: 27 }]));
  await typed(file, "10 | Yard | 2 | 15");
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  expect(m.model.sheets[0]?.cells.get(11, 2)?.formula?.stored).toBe("SUM(B2:B10)");
  expect(ends(file)).toEqual(through(10, false, [29, 29, COST + 30]));
});

it("a row typed over the total right under the list, which goes a row down, joins the names", async () => {
  const file = await teams(false, (s) => s.line(10, 1, [{ v: "Total" }, { f: "SUM(B2:B9)", v: 27 }]));
  const path = at(file, "sheets/Teams.md");
  const text = readFileSync(path, "utf8");
  expect(text).toMatch(/^10 \| Total .*$/mu);
  writeFileSync(path, text.replace(/^10 \| Total .*$/mu, "10 | Yard | 2 | 15 | =B10*C10\n11 | Total | =SUM(B2:B10)"));
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit, saved.text).toBe(0);
  expect(ends(file)).toEqual(through(10, false, [29, 29, COST + 30]));
  expect(outside(saved.text)).toEqual([]);
});

it("a row typed under the list's total stays outside, and the receipt says where it would be a row", async () => {
  const file = await teams(false, (s) => s.line(10, 1, [{ v: "Total" }, { f: "SUM(B2:B9)", v: 27 }]));
  append(file, "sheets/Teams.md", ["11 | Yard | 2 | 15"]);
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(outside(saved.text)).toEqual([
    "- Teams row 11 is outside the names Heads and Roll, as it stands under their total in row 10: to put it in, write it as a `+ |` line under row 9's",
  ]);
});

it("a name over a part of the list is named, as the row stays out of it", async () => {
  const s = new XSheet("Log");
  s.line(1, 1, [{ v: "Day" }, { v: "Hours" }]);
  for (let r = 2; r <= 9; r++) s.line(r, 1, [{ v: `Day ${r}` }, { v: r }]);
  const names = [
    { name: "Hours", formula: "Log!$B$2:$B$9" },
    { name: "Recent", formula: "Log!$B$6:$B$9" },
  ];
  const file = written("Log.xlsx", writeXlsx({ title: "Log", sheets: [s], names, date1904: false }));
  await runAo(["open", file], NO_RENDERER);
  const path = at(file, "sheets/Log.md");
  writeFileSync(path, readFileSync(path, "utf8").replace(/^(9 \| Day 9 .*)$/mu, "$1\n10 | Day 10 | 7"));
  const saved = await runAo(["save", file], NO_RENDERER);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  expect(m.model.names.map((n) => n.formula)).toEqual(["Log!$B$2:$B$10", "Log!$B$6:$B$9"]);
  expect(outside(saved.text)).toEqual(["- Log row 10 is outside the name Recent (B6:B9), over a part of the list"]);
});
