// A new sheet that a save fills past one printed page repeats the header it freezes atop each page, also where its line
// in book.md asks for a set-up of its own that names no rows; rows its line names stay, and a sheet of one page takes
// none. A sheet the file had keeps its set-up: the receipt says that only its first page shows the header, and the
// words that repeat it. A Letter page holds about 46 rows of 14.4 points at Excel's Normal margins.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

const HEAD = "Berth\tRenter\tFee";

/** `n` rows under a header in row `head`, as lines of a sheet's file. */
const rows = (n: number, head: number): string =>
  Array.from({ length: n }, (_, k) => {
    const r = head + 1 + k;
    return `A${r}: B-${r}\nB${r}: Quince Rowers\nC${r}: ${r * 3}.50`;
  }).join("\n");

/** A new workbook whose Sheet1 line in book.md takes `line` and whose cells are `cells`, saved: the receipt and book.md. */
async function made(line: string, cells: string): Promise<{ receipt: string; book: string }> {
  const file = written("Berths.xlsx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const book = join(`${file}.ao`, "book.md");
  writeFileSync(book, readFileSync(book, "utf8").replace("1. Sheet1", `1. Sheet1${line}`));
  const sheet = join(`${file}.ao`, "sheets", "Sheet1.md");
  writeFileSync(sheet, `${readFileSync(sheet, "utf8").trimEnd()}\n${cells}\n`);
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit).toBe(0);
  const laid = readFileSync(book, "utf8").split("\n");
  return { receipt: saved.text, book: laid.find((l) => l.startsWith("1. Sheet1")) ?? "" };
}

const header = (row: number): string =>
  HEAD.split("\t")
    .map((h, k) => `${"ABC"[k] ?? ""}${row}: ${h}`)
    .join("\n");

/** Sheet "Berths" of a file on disk: `n` rows under a frozen header, one page wide. */
function berths(n: number, repeated: boolean): string {
  const s = new XSheet("Berths");
  s.line(
    1,
    1,
    HEAD.split("\t").map((v) => ({ v })),
  );
  for (let r = 2; r <= n + 1; r++) s.line(r, 1, [{ v: `B-${r}` }, { v: "Quince Rowers" }, { v: r * 3 }]);
  s.freeze = { rows: 1, cols: 0 };
  const names = repeated ? [{ name: "_xlnm.Print_Titles", formula: "Berths!$1:$1", local: 0 }] : [];
  return written(
    "Pier.xlsx",
    writeXlsx({ title: "Pier", sheets: [s], names, date1904: false }),
  );
}

/** What the save of 60 more rows under a sheet of 30 says of its header. */
async function grown(repeated: boolean): Promise<string[]> {
  const file = berths(30, repeated);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const path = join(`${file}.ao`, "sheets", "Berths.md");
  writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${rows(60, 31)}\n`);
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit).toBe(0);
  return saved.text.split("\n").filter((l) => l.includes("atop each page"));
}

describe("a new sheet past one printed page", () => {
  it("repeats the header it freezes where its line asks for one page wide alone", async () => {
    const { receipt, book } = await made(" · frozen at A2 · one page wide", `${header(1)}\n${rows(200, 1)}`);
    expect(book).toContain("prints row 1 atop each page");
    expect(receipt).toContain(
      "This save also set `prints row 1 atop each page`, its header: take those words off its line in book.md to print it once",
    );
  });

  it("repeats the header's own row, not the title frozen with it", async () => {
    const cells = `A1: Berth fees\n${header(3)}\n${rows(200, 3)}`;
    const { book } = await made(" · frozen at A4 · landscape", cells);
    expect(book).toContain("prints row 3 atop each page");
  });

  it("keeps the rows its line names", async () => {
    const cells = `A1: Berth fees\n${header(2)}\n${rows(200, 2)}`;
    const { receipt, book } = await made(" · frozen at A3 · prints rows 1 to 2 atop each page", cells);
    expect(book).toContain("prints rows 1 to 2 atop each page");
    expect(receipt).not.toContain("This save also set");
  });

  it("takes none where it prints on one page", async () => {
    const { book } = await made(" · frozen at A2 · one page wide", `${header(1)}\n${rows(20, 1)}`);
    expect(book).not.toContain("atop each page");
  });
});

describe("a sheet the file had that a save takes past one printed page", () => {
  it("is said to show its frozen header on its first page alone, with the words that repeat it", async () => {
    expect(await grown(false)).toEqual([
      "- Berths shows its header, row 1, on the first of its 2 pages alone; if the person wants it on each, ` · prints row 1 atop each page` on its line in book.md does that",
    ]);
  });

  it("is not named where its header repeats", async () => {
    expect(await grown(true)).toEqual([]);
  });
});
