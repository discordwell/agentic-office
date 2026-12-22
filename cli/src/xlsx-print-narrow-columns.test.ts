// A sheet set one page wide shrinks to fit its columns, and how much depends on how wide a program draws a column:
// Excel for Windows and LibreOffice draw Calibri's digit 7 pixels wide where Excel for Mac draws 8, so they shrink it
// less and its rows print taller. A table under a wrapped header and a chart ending at row 40, landscape, prints on 2
// pages there and on 1 in Excel for Mac: the receipt says 2, with Excel for Mac's 1 beside it, and that the chart is
// cut by the page's end. It said 1 tall and named no cut, while the drawing showed the chart's foot on a second page.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const COLS = "ABCDEFGHIJ";

/** A new workbook: notes, a wrapped header in row 10, 12 rows of figures, a chart at A27:J`end`; one page wide. */
async function savedWithChart(end: number): Promise<string> {
  const file = written("Flume.xlsx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const ao = `${file}.ao`;
  const heads = [
    "Eddy hour",
    "Hour starts",
    "Ostrel flume: mean drams",
    "Vandry flume: mean drams",
    "Change in litres",
    "Change %",
    "Ostrel flume: share of the day",
    "Vandry flume: share of the day",
    "Ostrel flume: gate checks",
    "Vandry flume: gate checks",
  ];
  const lines = [
    "A1: Drams through each flume per eddy hour (made-up figures)",
    "A2: Read from the spillway log; each row one hour.",
    ...[4, 5, 6, 7, 8].map((r) => `A${r}: Note line ${r} about the spillway log`),
    ...heads.map((h, i) => `${COLS[i] ?? ""}10: ${h}`),
    ...Array.from({ length: 12 }, (_, k) => [
      `A${11 + k}: '${String(8 + k).padStart(2, "0")}:00`,
      ...[..."BCDEFGHIJ"].map((c, i) => `${c}${11 + k}: ${10 + 3 * k + i}`),
    ]).flat(),
    "A24: Whole day",
  ];
  writeFileSync(join(ao, "sheets", "Sheet1.md"), `${lines.join("\n")}\n`);
  const chart = [
    `chart: column "Drams by hour" · at A27:J${end} · categories A11:A22`,
    "series C11:C22 named C10 · series D11:D22 named D10",
  ].join(" · ");
  const had = (name: string): string => readFileSync(join(ao, name), "utf8");
  writeFileSync(
    join(ao, "charts.md"),
    `${had("charts.md").replace("(no charts)", "").trimEnd()}\n## Sheet1\n${chart}\n`,
  );
  writeFileSync(
    join(ao, "book.md"),
    had("book.md").replace("1. Sheet1\n", "1. Sheet1 · one page wide · landscape · Letter\n"),
  );
  writeFileSync(
    join(ao, "format.md"),
    `${had("format.md").trimEnd()}\nwidths: A 34 · B 10 · C:J 13\nA10:J10: bold · wrap\n`,
  );
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(0);
  return r.text;
}

describe("a sheet one page wide whose columns print narrower in Excel for Windows and LibreOffice", () => {
  it("is said to print 2 pages tall there, with Excel for Mac's 1, and its chart cut by the page's end", async () => {
    const text = await savedWithChart(40);
    expect(text).toMatch(
      /^- Sheet1 prints about 1 page wide and 2 tall at about \d+% on Letter \(Excel for Mac: 1 tall at about 77%\)/mu,
    );
    expect(text).toContain("prints cut across pages 1 and 2 down");
  });

  it("is said to print 1 page tall where it does in both", async () => {
    const text = await savedWithChart(34);
    expect(text).toMatch(/^- Sheet1 prints about 1 page wide and 1 tall at about 77% on Letter/mu);
    expect(text).not.toContain("Excel for Mac");
    expect(text).not.toContain("prints cut across");
  });
});
