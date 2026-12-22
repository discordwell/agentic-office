// Text in a face ao has no widths of is measured with the face nearest to it, so a column fitted to it in Excel is not
// told to be widened: Aptos Narrow, Excel's default, goes by Calibri, whose digits it has and whose letters are up to a
// twentieth wider. What is cut off all the same is said with what it was measured by.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { withPart } from "./testing/book-part.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
// 42.9 digits of Aptos Narrow wide, by the font's own advances: Excel fits its column at 43.7 or a little over.
const TEXT = "Repairs to the slipway and the north jetty, second stage";
const CUT = /Cut off in print now:\n- (.*)\n/u;

interface Saved {
  /** The first line under the receipt's "Cut off in print now:", if it has one. */
  readonly cut: string | undefined;
  readonly receipt: string;
  /** The sheet's own line of columns too narrow, once laid out again, if it has one. */
  readonly narrow: string | undefined;
}

/** A workbook in the face, column A as wide as given, A2 written with the text beside a filled B2, and saved. */
async function saved(face: string, width: number): Promise<Saved> {
  const s = new XSheet("Jetties");
  s.cols.push({ min: 1, max: 1, width });
  s.line(1, 1, [{ v: "Punts" }, { v: "Thole" }]);
  s.line(2, 1, [{ v: "Tarring" }, { v: "Gudgeon yard" }]);
  const book = writeXlsx({ title: "Jetties", sheets: [s], names: [], date1904: false });
  const file = written("Jetties.xlsx", withPart(book, "xl/styles.xml", '<name val="Calibri"/>', `<name val="${face}"/>`));
  await runAo(["open", file], NO_RENDERER);
  const sheet = join(`${file}.ao`, "sheets", "Jetties.md");
  writeFileSync(sheet, `${readFileSync(sheet, "utf8")}A3: ${TEXT}\nB3: Thole yard\n`);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit, r.text).toBe(0);
  const narrow = /^# too narrow in print: .*$/mu.exec(readFileSync(sheet, "utf8"))?.[0];
  return { cut: CUT.exec(r.text)?.[1], receipt: r.text, narrow };
}

describe("text in a face ao has no widths of", () => {
  it("is not said to be cut off in a column fitted to it", async () => {
    const fitted = await saved("Aptos Narrow", 44);
    expect([fitted.cut, fitted.narrow]).toEqual([undefined, undefined]);
    expect((await saved("Calibri", 44)).cut).toContain("A3, which this save wrote, shows its text cut off");
  });

  it("is said to be cut off where it is, with the face it was measured by", async () => {
    const { cut, receipt, narrow } = await saved("Aptos Narrow", 38);
    expect(cut).toContain("A3, which this save wrote, shows its text cut off");
    const by = "Aptos Narrow is not here to measure, so its texts go by Calibri, set about as wide: a column that was fitted in Excel is right as it is";
    expect(receipt.split(by)).toHaveLength(2);
    expect(narrow).toContain(by);
    expect((await saved("Calibri", 38)).receipt).not.toContain("not here to measure");
  });

  it("goes by a face of its class where none is known to be as wide", async () => {
    const { receipt } = await saved("Coracle Sans", 30);
    expect(receipt).toContain("Coracle Sans is not here to measure, so its texts go by Arial, which can be a tenth out");
  });

  it("takes each character's place where the face gives every character the same", async () => {
    // 56 characters of one digit each: a face of narrow and wide letters shows them in 46.
    expect((await saved("Consolas", 50)).cut).toContain("width 58 shows it whole");
    expect((await saved("Calibri", 50)).cut).toBeUndefined();
  });
});
