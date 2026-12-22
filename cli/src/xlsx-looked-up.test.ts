// What a workbook's formulas look for by its words, in a SUMIF, a MATCH or a VLOOKUP: once a save writes the list anew,
// a label or a formula that still has the old word finds nothing and shows 0 or an empty cell, which no error tells of.
// The receipt names it with the word to write. And a list with a blank too many, or numbers held as text, whose
// formulas never found anything, is named at open.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

type Row = readonly [kind: string, piece: string, pounds: number];
const STOCK: readonly Row[] = [
  ["Timber", "Oak plank", 120],
  ["Rope", "Hemp coil", 45],
  ["Timber", "Ash oar", 80],
  ["Paint", "Red lead", 30],
  ["Rope", "Sisal coil", 25],
];

/** Sheet "Stock", a row a piece, and "Summary": pounds and pieces by the kind in column A, and two that name one kind and one piece. */
function yard(): string {
  const stock = new XSheet("Stock");
  stock.line(1, 1, [{ v: "Kind" }, { v: "Piece" }, { v: "Pounds" }]);
  STOCK.forEach((r, k) => stock.line(k + 2, 1, r.map((v) => ({ v }))));
  const summary = new XSheet("Summary");
  summary.line(1, 1, [{ v: "Kind" }, { v: "Pounds" }, { v: "Pieces" }]);
  ["Timber", "Rope", "Paint"].forEach((kind, k) => {
    const of = STOCK.filter((r) => r[0] === kind);
    summary.line(k + 2, 1, [
      { v: kind },
      { f: `SUMIF(Stock!$A$2:$A$6,A${k + 2},Stock!$C$2:$C$6)`, v: of.reduce((n, r) => n + r[2], 0) },
      { f: `COUNTIF(Stock!$A$2:$A$6,A${k + 2})`, v: of.length },
    ]);
  });
  summary.put(7, 1, { v: "Rope alone" });
  summary.put(7, 2, { f: 'SUMIF(Stock!$A$2:$A$6,"Rope",Stock!$C$2:$C$6)', v: 70 });
  summary.put(8, 1, { v: "An oar weighs" });
  summary.put(8, 2, { f: 'IFERROR(VLOOKUP("Ash oar",Stock!$B$2:$C$6,2,FALSE),"")', v: 80 });
  return bookFile("Yard.xlsx", [stock, summary]);
}

/** Sheet "Hires", months across, whose third is `third`, and "Pick", one month a row, looked up in it; "Codes" and what is ordered by them. */
function hires(third: string | number, code: string | number): string {
  const s = new XSheet("Hires");
  s.line(1, 1, [{ v: "Skiff" }, { v: "Jan" }, { v: "Feb" }, { v: third }]);
  s.line(2, 1, [{ v: "Wherry" }, { v: 3 }, { v: 4 }, { v: 5 }]);
  const pick = new XSheet("Pick");
  pick.line(1, 1, [{ v: "Month" }, { v: "Wherry" }]);
  ["Jan", "Feb", "Mar"].forEach((m, k) =>
    pick.line(k + 2, 1, [{ v: m }, { f: `IFERROR(INDEX(Hires!$B$2:$D$2,MATCH(A${k + 2},Hires!$B$1:$D$1,0)),"")`, v: m === third ? 5 : k < 2 ? k + 3 : "" }]),
  );
  // FALSE() is how some programs write FALSE.
  const codes = new XSheet("Codes");
  codes.line(1, 1, [{ v: "Code" }, { v: "Piece" }, null, { v: "Ordered" }, { v: "Piece" }]);
  codes.line(2, 1, [{ v: code }, { v: "Oak plank" }, null, { v: 1042 }, { f: 'IFERROR(VLOOKUP(D2,$A$2:$B$3,2,FALSE()),"?")', v: code === 1042 ? "Oak plank" : "?" }]);
  codes.line(3, 1, [{ v: 1077 }, { v: "Ash oar" }]);
  return bookFile("Hires.xlsx", [s, pick, codes]);
}

type Edit = readonly [sheet: string, from: string, to: string];

/** The receipt's lines on what finds nothing, after a save of the edits, each made all through its sheet's file. */
async function saved(file: string, ...edits: readonly Edit[]): Promise<string[]> {
  await runAo(["open", file], {});
  for (const [sheet, from, to] of edits) {
    const path = join(`${file}.ao`, "sheets", `${sheet}.md`);
    const text = readFileSync(path, "utf8");
    expect(text).toContain(from);
    writeFileSync(path, text.replaceAll(from, to));
  }
  const out = await runAo(["save", file], {});
  expect(out.text).toContain("Saved ");
  return out.text.split("\n").filter((l) => /finds? nothing|still stands? in/u.test(l));
}
const opened = async (file: string): Promise<string[]> =>
  (await runAo(["open", file], {})).text.split("\n").filter((l) => /finds? nothing/u.test(l));

describe("a word that formulas look for", () => {
  it("is named where the save wrote another in the list, by its cell or its formula, with what they show now", async () => {
    expect(await saved(yard(), ["Stock", "| Timber |", "| Wood |"], ["Stock", "Ash oar", "Ash paddle"])).toEqual([
      'Summary!A2 ("Timber"): Summary!B2 and Summary!C2 look for it in Stock!A2:A6, which says "Wood" since this work, so they find nothing and show 0. Write "Wood" there, unless it means something else.',
      'Summary!B8: its formula looks for "Ash oar" in Stock!B2:B6, which says "Ash paddle" since this work, so it finds nothing and shows an empty cell. Write "Ash paddle" in the formula, unless it means something else.',
    ]);
  });

  it("is named where the save wrote another beside the formulas and left the list", async () => {
    expect(await saved(yard(), ["Summary", "| Paint |", "| Varnish |"])).toEqual([
      'Summary!A4 ("Varnish"): Summary!B4 and Summary!C4 look for it in Stock!A2:A6, which still says "Paint", so they find nothing and show 0. Write one word in both.',
    ]);
  });

  it.each<[string, readonly Edit[]]>([
    ["both say the new word", [["Stock", "| Timber |", "| Wood |"], ["Summary", "| Timber |", "| Wood |"]]],
    ["one piece of the kind goes to another", [["Stock", "Timber | Oak plank", "Paint | Oak plank"]]],
    ["the pieces of that kind are taken out", [["Stock", "5 | Paint | Red lead | 30\n", ""]]],
    ["a new label waits for its first piece", [["Summary", "Rope alone", "Rope only"], ["Summary", "4 | Paint |", "A5: Nails\nB5: =COUNTIF(Stock!$A$2:$A$6,A5)\n4 | Paint |"]]],
  ])("is not named where %s", async (_, edits) => {
    expect(await saved(yard(), ...edits)).toEqual([]);
  });
});

describe("a value that is there and not found", () => {
  it("is named at open: a blank at a header's end, a number held as text", async () => {
    expect(await opened(hires("Mar ", "1042"))).toEqual([
      'Formulas that find nothing though the value is there: Hires!D1 ("Mar ") ends in a blank, and Pick!B4 looks for "Mar"; Codes!A2 ("1042") is a number held as text, and Codes!E2 looks for the number. Put right what the request covers; name the rest in your reply.',
    ]);
  });

  it("is named by the save that writes a formula which misses it, and not by the next", async () => {
    const s = new XSheet("Codes");
    s.line(1, 1, [{ v: "Code" }, { v: "Piece" }, null, { v: "Ordered" }]);
    s.line(2, 1, [{ v: "1042" }, { v: "Oak plank" }, null, { v: 1042 }]);
    s.line(3, 1, [{ v: "1077" }, { v: "Ash oar" }]);
    const file = bookFile("Codes.xlsx", [s]);
    await runAo(["open", file], {});
    const path = join(`${file}.ao`, "sheets", "Codes.md");
    const add = async (line: string): Promise<string[]> => {
      writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${line}\n`);
      return (await runAo(["save", file], {})).text.split("\n").filter((l) => /finds? nothing/u.test(l));
    };
    expect(await add('E2: =IFERROR(VLOOKUP(D2,$A$2:$B$3,2,FALSE),"")')).toEqual([
      'Codes!A2 ("1042"): it is a number held as text, and Codes!E2 looks for the number, so it finds nothing and shows an empty cell. Write it there as a number.',
    ]);
    expect(await add("G1: Seen by Ysolt Fenn")).toEqual([]);
  });

  it("is not named where all is found, nor where the value is nowhere", async () => {
    expect([await opened(hires("Mar", 1042)), await opened(hires("Apr", 1050))]).toEqual([[], []]);
  });
});
