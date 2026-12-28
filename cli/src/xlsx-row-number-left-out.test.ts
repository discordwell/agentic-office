// Row lines typed without their sheet row, `14 | Pier 1 | 9 | 7 | =C5-D5` under a header of five columns: the first
// cell was read as row 14, so lines that begin with ticket numbers were scattered down the sheet, each one column to
// the left, and nothing was said. They go right under the line above them where that is plain; else none is written.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const HEAD = ["## A4:E8: a row a line, its cells in columns A to E · header row 4", "4 | Ticket | Pier | Paid | Due | Over"];
const TICKETS = [14, 122, 31, 58];
const path = (file: string): string => join(`${file}.ao`, "sheets/Query.md");

/** A workbook whose book.md adds a sheet Query. */
async function withQuery(): Promise<string> {
  const s = new XSheet("Tickets");
  s.line(1, 1, [{ v: "Tickets" }]);
  const file = bookFile("Tickets.xlsx", [s]);
  await runAo(["open", file], NO_RENDERER);
  const book = join(`${file}.ao`, "book.md");
  writeFileSync(book, `${readFileSync(book, "utf8")}2. Query\n`);
  return file;
}

/** Sheet Query's file written with `lines` under its title, and saved. */
async function saved(file: string, lines: readonly string[]): Promise<{ exit: number; text: string }> {
  writeFileSync(path(file), `${["A1: Tickets to query", ...lines].join("\n")}\n`);
  return runAo(["save", file], NO_RENDERER);
}

/** Sheet Query's rows under its header in the saved workbook, each as its row and its cells. */
function rows(file: string): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets.find((x) => x.name === "Query");
  return (s?.cells.rowNumbers() ?? [])
    .filter((r) => r > 4)
    .map((r) => {
      const cells = s?.cells.row(r) ?? [];
      const text = cells.map((c) => {
        if (c.formula !== null) return `=${c.formula.stored}`;
        return c.cached?.kind === "number" ? String(c.cached.n) : c.cached?.kind === "text" ? c.cached.s : "";
      });
      return `${r}, from column ${cells[0]?.at.col}: ${text.join(" | ")}`;
    });
}

const IN_PLACE = [
  "5, from column 1: 14 | Pier 0 | 9 | 7 | =C5-D5",
  "6, from column 1: 122 | Pier 1 | 10 | 8 | =C6-D6",
  "7, from column 1: 31 | Pier 2 | 11 | 9 | =C7-D7",
  "8, from column 1: 58 | Pier 3 | 12 | 10 | =C8-D8",
];

describe("row lines typed without their sheet row", () => {
  it("are written under the header where their formulas name those rows, and the receipt says so", async () => {
    const file = await withQuery();
    const lines = TICKETS.map((t, k) => `${t} | Pier ${k} | ${9 + k} | ${7 + k} | =C${5 + k}-D${5 + k}`);
    const { exit, text } = await saved(file, [...HEAD, ...lines]);
    expect(exit, text).toBe(0);
    expect(rows(file)).toEqual(IN_PLACE);
    expect(text).toContain(
      "sheets/Query.md lines 4 to 7 start with no sheet row, so 14, 122, 31 and 58 are read as their first cells, written in rows 5 to 8, right under row 4: a row line starts with its sheet row, `5 | 14 | Pier 0 | 9 | 7 | =C5-D5`",
    );
  });

  it("are written there where the heading has as many rows as there are lines", async () => {
    const file = await withQuery();
    const { exit, text } = await saved(file, [...HEAD, ...TICKETS.map((t, k) => `${t} | Pier ${k} | ${9 + k} | ${7 + k} | 2`)]);
    expect(exit, text).toBe(0);
    expect(rows(file)).toEqual(IN_PLACE.map((r) => r.replace(/=.*$/u, "2")));
  });

  it("go under the last row of a list the file has", async () => {
    const file = await withQuery();
    const row = (k: number): string => `${TICKETS[k]} | Pier ${k} | ${9 + k} | ${7 + k} | =C${5 + k}-D${5 + k}`;
    await saved(file, [...HEAD, `5 | ${row(0)}`, `6 | ${row(1)}`]);
    const text = readFileSync(path(file), "utf8").trimEnd();
    writeFileSync(path(file), `${text}\n${row(2)}\n${row(3)}\n`);
    const again = await runAo(["save", file], NO_RENDERER);
    expect(again.exit, again.text).toBe(0);
    expect(rows(file)).toEqual(IN_PLACE);
  });

  it("are not written where only their number could tell, and stay so in the next save", async () => {
    const file = await withQuery();
    const lines = ["14 | Pier 0 | 9 | 7 | 2", "31 | Pier 1 | 10 | 8 | 2"];
    const { exit, text } = await saved(file, [...HEAD, ...lines]);
    expect(exit).toBe(1);
    expect(rows(file)).toEqual([]);
    expect(text).toContain("lines 4 to 5 are not written");
    expect(text).toContain("write the sheet row before each, `5 | 14 | Pier 0 | 9 | 7 | 2`");
    expect(text).toContain("put a heading of their own over them, `## A14:E31: a row a line`");
    const kept = readFileSync(path(file), "utf8");
    expect(kept).toContain(`\n${lines.join("\n")}\n`);
    writeFileSync(path(file), kept.replace("A1: Tickets to query", "A1: Tickets to ask about"));
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(1);
    expect(rows(file)).toEqual([]);
    writeFileSync(path(file), readFileSync(path(file), "utf8").replace("14 | Pier 0", "5 | 14 | Pier 0").replace("31 | Pier 1", "6 | 31 | Pier 1"));
    const fixed = await runAo(["save", file], NO_RENDERER);
    expect(fixed.exit, fixed.text).toBe(0);
    expect(rows(file)).toEqual(["5, from column 1: 14 | Pier 0 | 9 | 7 | 2", "6, from column 1: 31 | Pier 1 | 10 | 8 | 2"]);
  });

  it("are told apart from new rows by the row under them: with one there, the receipt gives the `+ |` line", async () => {
    const file = await withQuery();
    const three = [0, 1, 2].map((k) => `${5 + k} | ${TICKETS[k]} | Pier ${k} | ${9 + k} | ${7 + k} | 2`);
    await saved(file, [...HEAD, ...three, "8 | All |  | 30 | 24 | 6"]);
    const text = readFileSync(path(file), "utf8");
    expect(text).toContain("\n8 | All");
    writeFileSync(path(file), text.replace("\n8 | All", "\n96 | Pier 2 | 11 | 9 | 2\n8 | All"));
    const r = await runAo(["save", file], NO_RENDERER);
    expect(r.exit).toBe(1);
    expect(r.text).toContain("`+ | 96 | Pier 2 | 11 | 9 | 2`, which puts a row in under the row line above it");
    expect(rows(file)).toHaveLength(4);
  });
});

it("a line whose first cell is a word is refused with what a row line starts with", async () => {
  const file = await withQuery();
  const { exit, text } = await saved(file, [...HEAD, "T-14 | Pier 0 | 9 | 7 | 2"]);
  expect(exit).toBe(1);
  expect(text).toContain("T-14 | Pier 0 | 9 | 7 | 2: a row line starts with its sheet row, as in `12 | …`, and this one has none: write its row and ` | ` before it");
});

describe("row lines that start with their sheet row", () => {
  it.each([
    ["far under the heading's rows, their formulas naming them", ["14 | Pier 0 | 9 | 7 | =B14-C14", "31 | Pier 1 | 10 | 8 | =B31-C31"], [14, 31]],
    ["past the heading's end, with a gap before the total", ["5 | 14 | Pier 0 | 9 | 7 | 2", "9 | 22 | Pier 1 | 10 | 8 | 2", "11 | All |  | 19 | 15"], [5, 9, 11]],
    ["under a heading of their own", ["## A14:E31: a row a line", "14 | Pier 0 | 9 | 7 | 2", "31 | Pier 1 | 10 | 8 | 2"], [14, 31]],
    ["a small summary under the list", ["5 | 14 | Pier 0 | 9 | 7 | 2", "15 | Paid | 9", "16 | Due | 7"], [5, 15, 16]],
  ] as const)("are written in it: %s", async (_, lines, where) => {
    const file = await withQuery();
    const { exit, text } = await saved(file, [...HEAD, ...lines]);
    expect(exit, text).toBe(0);
    expect(rows(file).map((r) => Number(r.split(",")[0]))).toEqual(where);
  });
});
