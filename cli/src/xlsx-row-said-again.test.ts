// A row a save adds that says again what a row of its table says, but for a date, and a value that differs from the one
// its column holds by a hyphen or a space alone, which a filter lists apart, are each named once in the receipt. A
// table whose own rows repeat but for their dates, a new row with a figure of its own, and a value the column already
// holds, in whichever way it is written, are not.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const DAY = { numFmt: "yyyy-mm-dd" };
const HEAD = "Much like what the table holds already, each to check:";
const PIER = "Piers and Slip\u2011ways";

type Row = readonly [string, string, string, number, number];
/** Sheet "Papers": a group, a body, a paper, and the days it was sent and heard, a row each from row 2. */
function papers(rows: readonly Row[]): string {
  const s = new XSheet("Papers");
  s.line(1, 1, ["Group", "Body", "Paper", "Sent", "Heard"].map((v) => ({ v, s: { font: { bold: true } } })));
  rows.forEach(([group, body, paper, sent, heard], k) =>
    s.line(k + 2, 1, [{ v: group }, { v: body }, { v: paper }, { v: sent, s: DAY }, { v: heard, s: DAY }]),
  );
  return bookFile("Papers.xlsx", [s]);
}
const BODIES = ["Quince Rowers", "Medlar Rowers", "Damson Sails"];
const REGISTER: Row[] = BODIES.flatMap((body, k): Row[] => [
  [k < 2 ? PIER : "Boats", body, "Yearly report", 46400 + k, 46410 + k],
  [k < 2 ? PIER : "Boats", body, "Spending plan", 46400 + k, 46410 + k],
]);

/** What a save that adds `lines` under the sheet's last row says is like what the table holds. */
async function said(file: string, ...lines: string[]): Promise<string[]> {
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const path = join(`${file}.ao`, "sheets", "Papers.md");
  writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${lines.join("\n")}\n`);
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit, saved.text).toBe(0);
  const all = saved.text.split("\n");
  const from = all.indexOf(HEAD);
  if (from < 0) return [];
  const to = all.findIndex((l, k) => k > from && !l.startsWith("- "));
  return all.slice(from + 1, to < 0 ? undefined : to);
}

describe("a row a save adds", () => {
  it.each([
    ["a new row", `+ | ${PIER} | Quince Rowers | Spending plan | 2027-01-13 | 2027-01-29`],
    ["a row line", `8 | ${PIER} | Quince Rowers | Spending plan | 2027-01-13 | 2027-01-29`],
  ])("is named where it says again what a row says but for a date: %s", async (_, line) => {
    expect(await said(papers(REGISTER), line)).toEqual([
      '- Papers row 8 says again what row 3 does but for "Heard", 2027-01-29 where row 3 has 2027-01-23: change row 3 if it is the same one',
    ]);
  });

  it("is named where it says all of it again", async () => {
    expect(await said(papers(REGISTER), "+ | Boats | Damson Sails | Yearly report | 2027-01-15 | 2027-01-25")).toEqual([
      "- Papers row 8 says again all that row 6 does: take one of them out if they are the same one",
    ]);
  });

  it("is not named where it says something of its own", async () => {
    expect(await said(papers(REGISTER), "+ | Boats | Damson Sails | Plan of moorings | 2027-01-15 | 2027-01-25")).toEqual([]);
  });

  it("is not named where the table's own rows repeat but for their dates", async () => {
    const weekly = [0, 7, 14].map((d): Row => ["Boats", "Quince Rowers", "Weekly log", 46400 + d, 46401 + d]);
    expect(await said(papers([...REGISTER, ...weekly]), "+ | Boats | Quince Rowers | Weekly log | 2027-02-03 | 2027-02-04")).toEqual([]);
  });
});

describe("a value a save writes", () => {
  it("is named where its column holds it with another hyphen, once for all its cells", async () => {
    const row = (paper: string): string => `+ | Piers and Slip-ways | Bullace Sails | ${paper} | 2027-02-01 | 2027-02-09`;
    expect(await said(papers(REGISTER), row("Yearly report"), row("Spending plan"))).toEqual([
      `- Papers A8 and 1 more "Piers and Slip-ways": the column has "${PIER}", in 4 cells, with a no-break hyphen (U+2011) for the hyphen, and a filter lists the two apart: write it as the column does`,
    ]);
  });

  it("is named where its column holds it with a no-break space or one space fewer", async () => {
    const line = "+ | Boats | Damson\u00a0Sails | Plan of  moorings | 2027-02-01 | 2027-02-09";
    const plan: Row = ["Boats", "Damson Sails", "Plan of moorings", 46402, 46412];
    expect(await said(papers([...REGISTER, plan]), line)).toEqual([
      '- Papers B9 "Damson⍽Sails": the column has "Damson Sails", in 3 cells, with a space for the no-break space (⍽), and a filter lists the two apart: write it as the column does',
      '- Papers C9 "Plan of  moorings": the column has "Plan of moorings", in 1 cell, with a space for the 2 spaces, and a filter lists the two apart: write it as the column does',
    ]);
  });

  it("is not named where the column holds it so too", async () => {
    const rows: Row[] = [...REGISTER, ["Piers and Slip-ways", "Bullace Sails", "Yearly report", 46403, 46413]];
    expect(await said(papers(rows), "+ | Piers and Slip-ways | Bullace Sails | Spending plan | 2027-02-01 | 2027-02-09")).toEqual([]);
  });
});
