// A count written under a column shown with decimals, by COUNT and its like or as a whole number whose label says it
// counts, shows whole: 13, not 13.0 or £13.00. It keeps the rest of the look it takes from the rows above. A figure
// worked out from a count, a whole number that is one of the column's own, a count in a column of counts someone shows
// with decimals, and a cell the save's own look line gives a number format keep theirs.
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
const ROWERS = ["Quince", "Medlar", "Damson", "Bullace", "Greengage"];
const [WEEKS, CREW] = [13, 10];
const crew = (k: number): string => `Rower ${(k % CREW) + 1}`;

/** Sheet "Oars": weeks, who rows and notes in A to C; each rower's load in E and F, `load` its formula, shown `code`, rows 2 to 11. */
function oars(load: (r: number) => string, code: string): string {
  const s = new XSheet("Oars");
  const bold = { font: { bold: true } };
  s.line(1, 1, ["Week", "Who", "Notes"].map((v) => ({ v, s: bold })));
  s.line(1, 5, ["Rower", "Load"].map((v) => ({ v, s: bold })));
  for (let k = 0; k < WEEKS; k++) s.line(k + 2, 1, [{ v: k + 1 }, { v: crew(k) }]);
  for (let k = 0; k < CREW; k++)
    s.line(k + 2, 5, [{ v: crew(k) }, { f: load(k + 2), v: k < 3 ? 1 : 0.5, s: { numFmt: code } }]);
  return bookFile("Oars.xlsx", [s]);
}
const HALF = (r: number): string => `COUNTIF($B$2:$B$14,E${r})*0.5`;

/** Sheet "Loads": a rower a row and its load, shown `code`, rows 2 to 6 and nothing under them. */
function loads(code: string): string {
  const s = new XSheet("Loads");
  s.line(1, 1, ["Rower", "Side", "Load"].map((v) => ({ v, s: { font: { bold: true } } })));
  ROWERS.forEach((v, k) =>
    s.line(k + 2, 1, [{ v }, { v: k % 2 === 0 ? "port" : "bow" }, { v: k + 0.5, s: { numFmt: code } }]),
  );
  return bookFile("Loads.xlsx", [s]);
}

/** The number format of the cell `at` after a save that puts `lines` in the sheet's file and `looks` in format.md. */
async function shown(file: string, at: [number, number], lines: (text: string) => string, looks = ""): Promise<string> {
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const name = file.endsWith("Oars.xlsx") ? "Oars" : "Loads";
  const path = join(`${file}.ao`, "sheets", `${name}.md`);
  writeFileSync(path, lines(readFileSync(path, "utf8").trimEnd()) + "\n");
  if (looks !== "") {
    const format = join(`${file}.ao`, "format.md");
    writeFileSync(format, readFileSync(format, "utf8").trimEnd() + `\n${looks}\n`);
  }
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit, saved.text).toBe(0);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const cell = m.model.sheets[0]?.cells.get(...at);
  return m.model.styles.xf(cell?.xf ?? (0 as never))?.code ?? "General";
}

const under =
  (...more: string[]) =>
  (text: string): string =>
    [text, ...more].join("\n");

describe("a count under a column shown with decimals", () => {
  it.each([
    ["cell lines", ["A7: Rowers in all", "C7: =COUNTA(A2:A6)"]],
    ["a row line", ["7 | Rowers in all |  | =COUNTA(A2:A6)"]],
    ["a new row", ["+ | Rowers in all |  | =COUNTA(A2:A6)"]],
    ["the difference of two counts", ["A7: Bow only", 'C7: =ROWS(A2:A6)-COUNTIF(B2:B6,"port")']],
    ["a whole number labelled so", ["7 | Number of rowers |  | 5"]],
    ["a whole number labelled so in a new row", ["+ | Rowers, count |  | 5"]],
  ])("shows whole, written in %s", async (_, lines) => {
    expect(await shown(loads("0.0"), [7, 3], under(...lines))).toBe("0");
  });

  it.each([
    ["£#,##0.00", "#,##0"],
    ["0.0%", "0"],
    ["#,##0.00", "#,##0"],
  ])("shows whole under %s", async (code, now) => {
    expect(await shown(loads(code), [7, 3], under("C7: =COUNTA(A2:A6)"))).toBe(now);
  });

  it("shows whole down a new column whose header says it counts", async () => {
    const trips = ["Number of trips", 3, 4, 2, 6, 1].map((v, k) => `E${k + 1}: ${v}`);
    const sails = ["Sail", 7.5, 6.5, 5.5, 4.5, 3.5].map((v, k) => `D${k + 1}: ${v}`);
    const looks = "## Loads\nD2:D6: number 0.0";
    const file = loads("0.0");
    expect(await shown(file, [3, 4], under(...sails), looks)).toBe("0.0");
    expect(await shown(file, [3, 5], under(...trips))).toBe("0");
  });

  it("shows whole among the block's rows, below the column's last figure", async () => {
    const at = await shown(oars(HALF, "0.0"), [14, 6], (t) =>
      t.replace(/^(14 \| 13 \| Rower 3).*$/mu, "$1 |  |  | Weeks filled | =COUNTA(B2:B14)"),
    );
    expect(at).toBe("0");
  });
});

describe("a figure under a column shown with decimals keeps the column's format", () => {
  it.each([
    ["half a count", ["A7: Half of them", "C7: =COUNTA(A2:A6)*0.5"]],
    ["a sum", ["A7: Total", "C7: =SUM(C2:C6)"]],
    ["a whole number of its own", ["7 | Medlar's sister |  | 3"]],
    ["an average of a number", ["7 | Average number of weeks |  | 3"]],
  ])("%s", async (_, lines) => {
    expect(await shown(loads("0.0"), [7, 3], under(...lines))).toBe("0.0");
  });

  it("a count in a column of counts shown so", async () => {
    const at = await shown(oars((r) => `COUNTIF($B$2:$B$14,E${r})`, "0.0"), [12, 6], (t) =>
      t.replace(/^(12 \| 11 \| Rower 1).*$/mu, "$1 |  |  | Rower 11 | =COUNTIF($$B$$2:$$B$$14,E12)"),
    );
    expect(at).toBe("0.0");
  });

  it("a count whose look line names a number format", async () => {
    expect(await shown(loads("0.0"), [7, 3], under("C7: =COUNTA(A2:A6)"), "## Loads\nC7: number 0.00")).toBe("0.00");
  });
});
