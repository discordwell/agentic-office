// A row line written right under a block's last row is a row of that block, as a `+ |` line's row is: its cells are
// read from the block's left column and it takes the look of the row above, and the receipt says so; a row line written
// right under that one takes the same look. Under a block that ends in a total row, a row takes no look of the total.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const ROW = { font: { italic: true, color: "7030A0" } };
const DAY = { ...ROW, numFmt: "ddd d mmm yy" };

/**
 * Sheet "Moths", from column `left`: a bold header, then three sightings, each italic and purple, the day shown "ddd d
 * mmm yy"; with `total`, a total row of the counts under them, bold.
 */
function moths(left: number, total: boolean): XSheet {
  const s = new XSheet("Moths");
  s.cols.push({ min: left + 1, max: left + 1, width: 14 });
  s.line(1, left, ["Moth", "Seen", "Count"].map((v) => ({ v, s: { font: { bold: true } } })));
  const rows: [string, number, number][] = [
    ["Lappet", 48335, 3],
    ["Ermine", 48342, 5],
    ["Footman", 48349, 2],
  ];
  rows.forEach(([moth, day, n], k) =>
    s.line(k + 2, left, [
      { v: moth, s: ROW },
      { v: day, s: DAY },
      { v: n, s: ROW },
    ]),
  );
  if (total)
    s.line(5, left, [
      { v: "Total", s: { font: { bold: true } } },
      null,
      { f: `SUM(${String.fromCharCode(66 + left)}2:${String.fromCharCode(66 + left)}4)`, v: 10 },
    ]);
  return s;
}

/** A saved cell's text, then its look: italic, its colour and its number format, as far as it has them. */
function looks(file: string, row: number, cols: readonly number[]): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return cols.map((col) => {
    const c = s?.cells.get(row, col);
    const k = c === undefined ? undefined : m.model.styles.classOf(c.xf);
    const v = c?.cached;
    const text = v?.kind === "text" ? v.s : v?.kind === "number" ? String(v.n) : "";
    const code = k?.numberFormat.code ?? "General";
    return [
      text,
      k?.font.italic === true ? "italic" : "",
      k?.font.color?.toUpperCase().includes("7030A0") === true ? "purple" : "",
      code === "General" ? "" : code,
    ]
      .filter((w) => w !== "")
      .join(" ");
  });
}

/** The workbook opened, `line` written after the sheet file's last row line, saved: the receipt. */
async function written(file: string, last: string, line: string): Promise<string> {
  await runAo(["open", file], NO_RENDERER);
  const sheet = join(`${file}.ao`, "sheets/Moths.md");
  const text = readFileSync(sheet, "utf8");
  const at = new RegExp(`\\n${last} \\|[^\\n]*\\n`, "u").exec(text)?.[0] ?? "";
  expect(at).not.toBe("");
  writeFileSync(sheet, text.replace(at, `${at}${line}\n`));
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(0);
  return r.text;
}

describe("a row line written under a block's last row", () => {
  it("takes the look of the row above, in each column of the block, and the receipt says so", async () => {
    const file = bookFile("Moths.xlsx", [moths(1, false)]);
    const receipt = await written(file, "4", "5 | Tiger |  | 4");
    expect(receipt).toContain("looks from row 4");
    expect(looks(file, 5, [1, 2, 3])).toEqual([
      "Tiger italic purple",
      "italic purple ddd d mmm yy",
      "4 italic purple",
    ]);
  });

  it("and the row line under it take the look of the block's last row, each", async () => {
    const file = bookFile("Moths.xlsx", [moths(1, false)]);
    const receipt = await written(file, "4", "5 | Tiger | 48356 | 4\n6 | Plume | 48363 | 1");
    expect([5, 6].map((row) => looks(file, row, [1, 2, 3]))).toEqual([
      ["Tiger italic purple", "48356 italic purple ddd d mmm yy", "4 italic purple"],
      ["Plume italic purple", "48363 italic purple ddd d mmm yy", "1 italic purple"],
    ]);
    expect(receipt).not.toContain("like A5");
  });

  it("is read from the block's left column", async () => {
    const file = bookFile("Moths.xlsx", [moths(2, false)]);
    await written(file, "4", "5 | Tiger |  | 4");
    expect(looks(file, 5, [1, 2, 3, 4])).toEqual([
      "",
      "Tiger italic purple",
      "italic purple ddd d mmm yy",
      "4 italic purple",
    ]);
  });

  it("under a total row takes no look of the total", async () => {
    const file = bookFile("Moths.xlsx", [moths(1, true)]);
    const receipt = await written(file, "5", "6 | Tiger |  | 4");
    expect(receipt).not.toContain("looks from row 5");
    expect(looks(file, 6, [1, 3])).toEqual(["Tiger", "4"]);
  });
});
