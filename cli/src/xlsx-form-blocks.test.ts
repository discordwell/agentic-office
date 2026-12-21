// A sheet laid out as a form, label rows, a small table with its header in the middle, then more label rows and the
// signatures: the sheet's file heads the table alone as a block, with the row that heads its columns, and a save that
// fills a figure beside its label is not told that the row leaves the table's columns empty. Labels beside their values
// are no table: a year or a date beside the first of them heads no column.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet, type XStyle } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const HEAD: XStyle = { font: { bold: true }, fill: "D9E1F2", border: "thin" };
const LABEL: XStyle = { font: { bold: true } };

interface Form {
  /** What ends each label over the table. */
  readonly mark?: ":" | "";
  /** Rows between the table and the labels with figures under it. */
  readonly gap?: number;
}

/** The first row under the table that holds a label for a figure, with `gap` rows between. */
const figures = (gap: number): number => 15 + gap;

/**
 * Sheet "Skep": labels with what they label in rows 3 to 6, sentences in rows 8 and 9, a table A11:E14 whose last two
 * columns are to be filled, labels of three figures to be filled in column D, and two signatures side by side.
 */
function skep({ mark = ":", gap = 2 }: Form): XSheet {
  const s = new XSheet("Skep");
  s.put(1, 1, { v: "HIVE RETURN", s: LABEL });
  const labels = [["To", "Teasel Apiary"], ["From", "[Name]"], ["Dated", "[Day]"], ["Hive", "[Hive]"]];
  labels.forEach(([label = "", v = ""], k) =>
    s.line(3 + k, 1, [{ v: `${label}${mark}`, ...(mark === "" ? {} : { s: LABEL }) }, { v }]),
  );
  s.put(8, 1, { v: "1. We refer to the hive agreement, whose words mean the same here." });
  s.put(9, 1, { v: "2. We state for the season that ends on [Day]:" });
  s.line(11, 1, ["Limit", "Rule", "Allowed", "Counted", "Within"].map((v) => ({ v, s: HEAD })));
  const rows = [["Queens", "2(a)", "at most one"], ["Supers", "2(b)", "at most four"], ["Drones", "2(c)", "at most ninety"]];
  rows.forEach((row, k) => s.line(12 + k, 1, row.map((v) => ({ v, s: { border: "thin" } }))));
  const first = figures(gap);
  if (gap > 1) s.put(first - 1, 1, { v: "3. The counts are worked out from these figures:" });
  ["Combs lifted", "Combs owed", "Combs kept"].forEach((v, k) => s.put(first + k, 1, { v }));
  s.line(first + 4, 1, [{ v: "Signed:" }, null, { v: "Signed:" }]);
  s.line(first + 5, 1, [{ v: "Warden" }, null, { v: "Warden" }]);
  return s;
}

/** The form opened: its file, and its sheet's file in the folder. */
async function opened(form: Form): Promise<{ file: string; path: string }> {
  const file = bookFile("Skep.xlsx", [skep(form)]);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  return { file, path: join(`${file}.ao`, "sheets", "Skep.md") };
}

const blocks = (path: string): string[] =>
  readFileSync(path, "utf8").split("\n").filter((l) => l.startsWith("## "));

describe("a sheet laid out as a form", () => {
  it.each([
    ["whose labels end in a colon", ":"],
    ["whose labels look like any other text", ""],
  ] as const)("%s has its table headed as a block, by the row that heads its columns", async (_, mark) => {
    const { path } = await opened({ mark });
    const table = "## A11:E14: a row a line, its cells in columns A to E · header row 11";
    if (mark === ":") expect(blocks(path)).toEqual([table]);
    else expect(blocks(path)).toContain(table);
  });

  it.each([2, 0])("filled in with its figures %i rows under the table names no cell as left empty", async (gap) => {
    const { file, path } = await opened({ gap });
    const cells = [412, 35, 377].map((n, k) => ({ at: `D${figures(gap) + k}`, n }));
    const lines = cells.map(({ at, n }) => `${at}: ${n}`).join("\n");
    writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${lines}\n`);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    for (const { at, n } of cells) expect(saved.text).toContain(`${at} (empty) → ${n}`);
    expect(saved.text).not.toContain("leaves");
  });

  const PLAIN: XStyle = {};
  const DAY: XStyle = { numFmt: "d mmm yyyy" };
  it.each([
    ["a year over a rate, a month and a fee", [[2031, PLAIN], [0.04, { numFmt: "0.00%" }], [6, PLAIN], [40, { numFmt: "$#,##0" }]]],
    ["a day over other days", [[48000, DAY], [48031, DAY], [48060, DAY], [48091, DAY]]],
  ] as const)("has labels beside their values, %s, a cell a line and headed by none of them", async (_, values) => {
    const s = new XSheet("Skep");
    ["Season", "Swarm rate", "Lift month", "Hive fee"].forEach((v, k) => {
      const [n, style] = values[k] ?? [0, PLAIN];
      s.line(3 + k, 1, [{ v }, { v: n, s: style }]);
    });
    s.put(8, 1, { v: "Hives by row", s: LABEL });
    s.line(9, 1, ["Row", "Hives", "Note"].map((v) => ({ v, s: HEAD })));
    [["North", 4, "old"], ["South", 7, "new"], ["West", 3, "new"]].forEach((row, k) => s.line(10 + k, 1, row.map((v) => ({ v }))));
    const file = bookFile("Skep.xlsx", [s]);
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    const path = join(`${file}.ao`, "sheets", "Skep.md");
    expect(blocks(path)).toEqual(["## A9:C12: a row a line, its cells in columns A to C · header row 9"]);
    expect(readFileSync(path, "utf8")).toMatch(/^A3: Season\nB3: /mu);
  });

  it("has a table of one year's figures headed by the row that names the year", async () => {
    const s = new XSheet("Skep");
    s.line(3, 1, [{ v: "Honey" }, { v: 2031 }]);
    ["Spring", "Summer", "Autumn"].forEach((v, k) => s.line(4 + k, 1, [{ v }, { v: 120 + k, s: { numFmt: "#,##0" } }]));
    const file = bookFile("Skep.xlsx", [s]);
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    expect(blocks(join(`${file}.ao`, "sheets", "Skep.md"))).toEqual([
      "## A3:B6: a row a line, its cells in columns A to B · header row 3",
    ]);
  });
});
