// COUNTIF, SUMIF, AVERAGEIF and their IFS forms, typed new, store what Excel shows: "<>closed" takes in empty cells
// and numbers, "<=m" the words up to m, ">=50%" the numbers from 0.5, and "=" the cells that hold nothing; the range
// to sum is as large as the one the criterion looks at; and ranges of two sizes in an IFS form give #VALUE!.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { typedFormulas } from "./testing/typed-formulas.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** A state with one left empty and one a number, hours that tell by their sum which rows were taken, and a share. */
const JOBS = [
  "A1: state",
  "B1: hours",
  "C1: share",
  "A2: open",
  "B2: 1",
  "C2: 0.5",
  "A3: closed",
  "B3: 2",
  "C3: 0.25",
  "B4: 4",
  "C4: 0.75",
  "A5: 7",
  "B5: 8",
  "C5: 1",
  "A6: Closed",
  "B6: 16",
  "C6: 0.1",
  "A7: on hold",
  "B7: 32",
  "C7: 0.5",
  "A8: open",
  "B8: 64",
  "C8: 0.2",
  "D1: <>closed",
  "D2: closed",
  "D3: <=on hold",
  'D4: ="<>"&D2',
  "D6: >=50%",
  'D7: ="<="&A7',
  "G2: 46081",
  "G3: 46082",
  "G4: 46100",
  "H2: x",
  'H3: =IF(H2="y",1,"")',
  "H5: 3",
];

describe("a criterion of COUNTIF and its family typed new", () => {
  it.each<readonly [string, readonly (readonly [string, number | string])[]]>([
    [
      "other than a word, which an empty cell and a number are",
      [
        ['COUNTIF(A2:A10,"<>closed")', 7],
        ['SUMIF(A2:A8,"<>closed",B2:B8)', 109],
        ['COUNTIFS(A2:A8,"<>closed",B2:B8,">5")', 3],
        ['AVERAGEIFS(B2:B8,A2:A8,"<>closed")', 21.8],
        ['MINIFS(B4:B8,A4:A8,"<>closed")', 4],
        ['MAXIFS(B3:B6,A3:A6,"<>closed")', 8],
        ['COUNTIFS(A2:A8,"<>closed",A2:A8,"<>open",A2:A8,"<>on hold")', 2],
        ['SUMIF(A2:A8,"<>"&D2,B2:B8)', 109],
        ['SUMIFS(B2:B8,A2:A8,"<>"&D2,A2:A8,"<>"&D5)', 105],
      ],
    ],
    [
      "as another cell holds it",
      [
        ["SUMIF(A2:A8,D1,B2:B8)", 109],
        ["SUMIF(A2:A8,D4,B2:B8)", 109],
        ["SUMIF(A2:A8,D3,B2:B8)", 50],
        ["SUMIF(A2:A8,D7,B2:B8)", 50],
        ["SUMIF(C2:C8,D6,B2:B8)", 45],
        ["SUMIF(A2:A8,D2,B2:B8)", 18],
      ],
    ],
    [
      "up to a word, or from it on",
      [
        ['SUMIF(A2:A8,"<=on hold",B2:B8)', 50],
        ['SUMIF(A2:A8,">=on hold",B2:B8)', 97],
        ['SUMIF(A2:A8,">="&A7,B2:B8)', 97],
        ['SUMIF(B2:B8,">="&B6)', 112],
        ['COUNTIFS(A2:A8,">=d",A2:A8,"<p")', 3],
      ],
    ],
    [
      "a number written as Excel reads one",
      [
        ['SUMIF(C2:C8,">=50%",B2:B8)', 45],
        ['COUNTIF(B2:B8,">$20")', 2],
        ['COUNTIF(C2:C8,">=9:00")', 4],
        ['COUNTIF(G2:G4,">=March 1, 2026")', 2],
      ],
    ],
    [
      "holding nothing",
      [
        ['COUNTIF(H2:H5,"=")', 1],
        ['COUNTIF(H2:H5,"="&D5)', 1],
        ['COUNTIF(H2:H5,"")', 2],
      ],
    ],
    [
      "over ranges of two sizes",
      [
        ['SUMIF(A2:A8,"open",B2)', 65],
        ['SUMIF(A2:A8,"open",B2:B3)', 65],
        ['SUMIF(A2:A3,"open",B2:B8)', 1],
        ['AVERAGEIF(A2:A8,"closed",B2)', 9],
        ['SUMIFS(B2:B8,A2:A7,"open")', "#VALUE!"],
        ['COUNTIFS(A2:A8,"open",B2:B7,">1")', "#VALUE!"],
      ],
    ],
  ])("takes the cells %s", async (_, cases) => {
    const { values } = await typedFormulas(JOBS, cases.map(([f]) => f));
    expect(cases.map(([f], i) => [f, values[i]])).toEqual(cases);
  });

  it("counts several criteria at once in an array formula a book holds", async () => {
    const s = new XSheet("Jobs");
    const cells = [["open", "<>closed"], ["closed", "open"], ["open", "closed"], ["on hold", "open"]];
    cells.forEach(([state, asked], i) => {
      s.line(i + 2, 1, [{ v: state ?? "" }, { v: asked ?? "" }]);
    });
    const array = (row: number, f: string, v: number): void =>
      s.put(row, 4, { f, v, store: { kind: "array", ref: `D${row}`, dynamic: true } });
    array(1, "SUM(COUNTIF(A2:A5,B2:B3))", 5);
    array(2, 'SUM((A2:A5="open")*1)+COUNTIF(A2:A5,"<>closed")', 5);
    const file = bookFile("Jobs.xlsx", [s]);
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    const sheet = join(`${file}.ao`, "sheets/Jobs.md");
    writeFileSync(sheet, readFileSync(sheet, "utf8").replace("on hold", "closed"));
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit, saved.text).toBe(0);
    const m = modelOf(new Uint8Array(readFileSync(file)));
    if (typeof m === "string") throw new Error(m);
    const now = [1, 2].map((row) => m.model.sheets[0]?.cells.get(row, 4)?.cached);
    expect(now).toEqual([{ kind: "number", n: 4 }, { kind: "number", n: 4 }]);
  });
});
