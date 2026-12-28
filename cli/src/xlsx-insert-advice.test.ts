// A sheet line changed in the save that inserts a row: a range line that spans the insert is written as the folder
// laid it out and grows with the row, and a line that names only the inserted row is refused with a line to write for
// each row it could mean. Each of those, written in the next save, stores what the line meant: its formula's
// references move with the rows they read. Every formula and value is read from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { copied, removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Chaff": a sheaf a row, what it threshed, and in C what it gleaned, each row's formula of its own form. */
function chaff(): XSheet {
  const s = new XSheet("Chaff");
  s.line(1, 1, [{ v: "Sheaf" }, { v: "Threshed" }, { v: "Gleaned" }]);
  s.line(2, 1, [{ v: "Teff" }, { v: 10 }, { f: "B2*2", v: 20 }]);
  s.line(3, 1, [{ v: "Emmer" }, { v: 20 }, { f: "B3+5", v: 25 }]);
  s.line(4, 1, [{ v: "Fonio" }, { v: 30 }, { f: "B4-1", v: 29 }]);
  return s;
}

/** Sheet "Chaff" with `rows` sheaves: what each threshed, its husk, and in D one formula, threshed less husk. */
function husked(rows: number): XSheet {
  const s = new XSheet("Chaff");
  s.line(1, 1, [{ v: "Sheaf" }, { v: "Threshed" }, { v: "Husk" }, { v: "Gleaned" }]);
  const data: [string, number, number][] = [
    ["Teff", 12.34, 2.1],
    ["Emmer", 25.67, 3.2],
    ["Fonio", 40.11, 4.3],
  ];
  data.slice(0, rows).forEach(([name, threshed, husk], k) => {
    const r = k + 2;
    s.line(r, 1, [{ v: name }, { v: threshed }, { v: husk }, { f: `B${r}-C${r}`, v: threshed - husk }]);
  });
  return s;
}

const sheetOf = (file: string): string => join(`${file}.ao`, "sheets/Chaff.md");

/** The sheet file's lines through `edit`. */
function edited(file: string, edit: (lines: string[]) => string[]): void {
  const lines = readFileSync(sheetOf(file), "utf8").trimEnd().split("\n");
  writeFileSync(sheetOf(file), `${edit(lines).join("\n")}\n`);
}

/** `added` put right under the line that starts with `at`. */
const under =
  (at: string, ...added: string[]) =>
  (lines: string[]): string[] =>
    lines.flatMap((l) => (l.startsWith(at) ? [l, ...added] : [l]));

/** Each named cell of the saved sheet: its formula as stored with its value rounded to 2 places, else its value. */
function cells(file: string, ...ats: string[]): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return ats.map((at) => {
    const c = s?.cells.get(Number(at.slice(1)), at.charCodeAt(0) - 64);
    const v = c?.cached;
    const shown =
      v?.kind === "number" ? String(Math.round(v.n * 100) / 100) : v?.kind === "text" ? v.s : "";
    return c?.formula == null ? shown : `=${c.formula.stored} → ${shown}`;
  });
}

/** The address a sheet line names: its row's number for a row line, else its cell or range. */
const addressOf = (line: string): string | undefined =>
  /^(\d+) \| /u.exec(line)?.[1] ?? /^([A-Z]+\d+(?::[A-Z]+\d+)?): /u.exec(line)?.[1];

/**
 * Each line the refusal says to write, written in the next save: on a copy of the saved file opened anew, in place of
 * the line that names its address, or added where none does. The copy for each, with the line written.
 */
async function eachFollowed(file: string, receipt: string): Promise<Map<string, string>> {
  const advice = [...receipt.matchAll(/`([^`]+)` for the (?:new row|row that was \d+)/gu)].map((m) => m[1] ?? "");
  expect(advice).toHaveLength(2);
  const out = new Map<string, string>();
  for (const [k, line] of advice.entries()) {
    const copy = copied(file, `Chaff${k}.xlsx`);
    await runAo(["open", copy], NO_RENDERER);
    edited(copy, (lines) => {
      const at = lines.findIndex((l) => addressOf(l) === addressOf(line));
      return at < 0 ? [...lines, line] : lines.with(at, line);
    });
    const r = await runAo(["save", copy], NO_RENDERER);
    expect(r.exit).toBe(0);
    out.set(line, copy);
  }
  return out;
}

describe("a range line changed in the save that inserts a row between its rows", () => {
  it("is written as laid out and grows with the inserted row, which takes its formula", async () => {
    const file = bookFile("Chaff.xlsx", [husked(2)]);
    await runAo(["open", file], NO_RENDERER);
    edited(file, (lines) => {
      const range = lines.findIndex((l) => l.startsWith("D2:D3: =B2-C2"));
      expect(range).toBeGreaterThan(0);
      return under("C2: ", "insert 1 row after 2")(lines.with(range, "D2:D3: =ROUND(B2-C2,1)"));
    });
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(cells(file, "D2", "D3", "A4", "D4")).toEqual([
      "=ROUND(B2-C2,1) → 10.2",
      "=ROUND(B3-C3,1) → 0",
      "Emmer",
      "=ROUND(B4-C4,1) → 22.5",
    ]);
  });

  it("does so with the new row's own lines right under the insert", async () => {
    const file = bookFile("Chaff.xlsx", [husked(3)]);
    await runAo(["open", file], NO_RENDERER);
    edited(file, (lines) => {
      const range = lines.findIndex((l) => l.startsWith("D2:D4: =B2-C2"));
      expect(range).toBeGreaterThan(0);
      const added = ["insert 1 row after 2", "A3: Durum", "B3: 6.78", "C3: 1.5"];
      return under("2 | Teff", ...added)(lines.with(range, "D2:D4: =ROUND(B2-C2,1)"));
    });
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(cells(file, "D2", "A3", "D3", "A4", "D4", "D5")).toEqual([
      "=ROUND(B2-C2,1) → 10.2",
      "Durum",
      "=ROUND(B3-C3,1) → 5.3",
      "Emmer",
      "=ROUND(B4-C4,1) → 22.5",
      "=ROUND(B5-C5,1) → 35.8",
    ]);
  });
});

/** The book opened, a row inserted after row 2 with Durum's lines under it, `edit` made, saved: the receipt. */
async function refused(edit: (lines: string[]) => string[]): Promise<{ file: string; text: string }> {
  const file = bookFile("Chaff.xlsx", [chaff()]);
  await runAo(["open", file], NO_RENDERER);
  edited(file, (lines) => edit(under("2 | Teff", "insert 1 row after 2", "A3: Durum", "B3: 7")(lines)));
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit).toBe(1);
  expect(saved.text).toContain("row 3 is both the row `insert 1 row after 2` adds");
  return { file, text: saved.text };
}

describe("a row's line with its own formula changed, right under the lines of the row the same save inserts", () => {
  it("is that row's: its formula is written where the insert moves the row, over the cells it names", async () => {
    const file = bookFile("Chaff.xlsx", [chaff()]);
    await runAo(["open", file], NO_RENDERER);
    const added = under("2 | Teff", "insert 1 row after 2", "A3: Durum", "B3: 7");
    edited(file, (lines) =>
      added(lines).map((l) => (l.startsWith("3 | Emmer") ? "3 | Emmer | 20 | =B3+6" : l)),
    );
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
    expect(cells(file, "A3", "B3", "A4", "C4", "C5")).toEqual(["Durum", "7", "Emmer", "=B4+6 → 26", "=B5-1 → 29"]);
  });
});

describe("a line of a row's own formula, refused as naming the row the same save inserts", () => {
  it("as a cell line: each line it says to write stores what it means", async () => {
    const { file, text } = await refused((lines) => [...lines, "C3: =B3+6"]);
    const [mine, theirs] = [...(await eachFollowed(file, text)).values()];
    expect({ mine: cells(mine ?? "", "C3", "C4"), theirs: cells(theirs ?? "", "C4", "C5") }).toEqual({
      mine: ["=B3+6 → 13", "=B4+5 → 25"],
      theirs: ["=B4+6 → 26", "=B5-1 → 29"],
    });
  });

  it("whose formula reads the row above, which no insert moves", async () => {
    const { file, text } = await refused((lines) => [...lines, "C3: =B2+B3"]);
    const [mine, theirs] = [...(await eachFollowed(file, text)).values()];
    expect({ mine: cells(mine ?? "", "C3"), theirs: cells(theirs ?? "", "C4") }).toEqual({
      mine: ["=B2+B3 → 17"],
      theirs: ["=B2+B4 → 30"],
    });
  });
});

describe("a range line over only the rows an insert adds, away from its insert line", () => {
  it("is refused, and each line it says to write stores what it means", async () => {
    const file = bookFile("Chaff.xlsx", [chaff()]);
    await runAo(["open", file], NO_RENDERER);
    const added = ["insert 2 rows after 2", "A3: Durum", "B3: 7", "A4: Kamut", "B4: 8"];
    edited(file, (lines) => [...under("2 | Teff", ...added)(lines), "D3:D4: =B3*2"]);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(1);
    const [mine, theirs] = [...(await eachFollowed(file, saved.text)).values()];
    expect({
      mine: cells(mine ?? "", "D3", "D4", "D5"),
      theirs: cells(theirs ?? "", "D3", "D4", "D5", "D6"),
    }).toEqual({
      mine: ["=B3*2 → 14", "=B4*2 → 16", ""],
      theirs: ["", "", "=B5*2 → 40", "=B6*2 → 60"],
    });
  });
});

/**
 * The book opened, `above` made, a row inserted after row 3 with Durum's lines under it and `D4: =B3+B4` at the file's
 * end, saved: refused, and each line it says to write followed. A row moved by a line above the insert moves the new
 * row's number and the old row 4's.
 */
async function followedAbove(above: (lines: string[]) => string[]): Promise<string[]> {
  const file = bookFile("Chaff.xlsx", [chaff()]);
  await runAo(["open", file], NO_RENDERER);
  edited(file, (lines) => [...above(under("3 | Emmer", "insert 1 row after 3", "A4: Durum", "B4: 7")(lines)), "D4: =B3+B4"]);
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit).toBe(1);
  expect(saved.text).toContain("row 4 is both the row `insert 1 row after 3` adds");
  return [...(await eachFollowed(file, saved.text)).values()];
}

describe("a line naming the row an insert adds, with a row deleted or inserted above the insert", () => {
  it("deleted by removing its row line: each line it says to write stores what it means", async () => {
    const [mine = "", theirs = ""] = await followedAbove((ls) => ls.filter((l) => !l.startsWith("2 | Teff")));
    expect({ mine: cells(mine, "A3", "D3", "D4", "D5"), theirs: cells(theirs, "A4", "D3", "D4", "D5") }).toEqual({
      mine: ["Durum", "=B2+B3 → 27", "", ""],
      theirs: ["Fonio", "", "=B2+B4 → 50", ""],
    });
  });

  it("deleted by a delete line: each line it says to write stores what it means", async () => {
    const [mine = "", theirs = ""] = await followedAbove((ls) => [...ls, "delete row 2"]);
    expect({ mine: cells(mine, "A3", "D3", "D4", "D5"), theirs: cells(theirs, "A4", "D3", "D4", "D5") }).toEqual({
      mine: ["Durum", "=B2+B3 → 27", "", ""],
      theirs: ["Fonio", "", "=B2+B4 → 50", ""],
    });
  });

  it("inserted: each line it says to write stores what it means", async () => {
    const [mine = "", theirs = ""] = await followedAbove(under("1 | Sheaf", "insert 1 row after 1", "A2: Kamut", "B2: 1"));
    expect({ mine: cells(mine, "A5", "D5", "D6"), theirs: cells(theirs, "A6", "D5", "D6") }).toEqual({
      mine: ["Durum", "=B4+B5 → 27", ""],
      theirs: ["Fonio", "", "=B4+B6 → 50"],
    });
  });
});
