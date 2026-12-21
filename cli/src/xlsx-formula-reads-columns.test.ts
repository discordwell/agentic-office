// A formula a save writes says which columns of a block with a header row it reads, by letter and header: a block's
// row lines start with the row's number, which an agent can count as column A, so a formula one column over is
// written and its results alone look wrong. Another sheet's columns carry its name; past four, the rest are counted.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Stalls": the day a stall joined, the stall, its stallholder and hamlet, and its fee. */
function stalls(): XSheet {
  const s = new XSheet("Stalls");
  s.line(1, 1, ["joined", "stall", "stallholder", "hamlet", "fee"].map((v) => ({ v })));
  const rows: [string, string, string, string, number][] = [
    ["2025-01-04", "Tamarisk Barn", "Tam Wex", "Pilby", 40],
    ["2025-02-11", "Sallowfield", "Sela Boon", "Ostcombe", 35],
    ["2025-03-02", "Tamarisk Barn", "Mab Hurst", "Pilby", 40],
    ["2025-03-19", "Sallowfield", "Tam Wex", "Ostcombe", 35],
  ];
  rows.forEach((r, k) => s.line(k + 2, 1, r.map((v) => ({ v }))));
  return s;
}

/** Sheet "Dues": a hamlet a row. */
function dues(): XSheet {
  const s = new XSheet("Dues");
  s.line(1, 1, [{ v: "hamlet" }, { v: "dues" }]);
  s.line(2, 1, [{ v: "Pilby" }]);
  s.line(3, 1, [{ v: "Ostcombe" }]);
  return s;
}

/** The book opened, `lines` written at the end of `sheet`'s file, saved: the receipt line of `line`'s text. */
async function receiptOf(sheet: string, lines: readonly string[]): Promise<string> {
  const file = bookFile("Stalls.xlsx", [stalls(), dues()]);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const path = join(`${file}.ao`, `sheets/${sheet}.md`);
  writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${lines.join("\n")}\n`);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(0);
  return r.text;
}

const lineOf = (text: string, has: string): string => text.split("\n").find((l) => l.includes(has)) ?? "";

it("names the column a fill reads by its header, so a formula on the next column over is seen", async () => {
  const text = await receiptOf("Stalls", ["F1: seen before", 'F2:F5: =IF(COUNTIF(C$1:C1,C2)>0,"again","")']);
  expect(lineOf(text, "F2:F5 filled")).toContain(`, reading C "stallholder", and `);
});

it("names another sheet's columns with its name, and a cell line's formula too", async () => {
  const text = await receiptOf("Dues", ["B2: =SUMIFS(Stalls!E:E,Stalls!D:D,A2)"]);
  expect(lineOf(text, "B2 (empty)")).toContain(`, reading Stalls!E "fee", Stalls!D "hamlet"`);
});

it("counts the columns past four", async () => {
  const text = await receiptOf("Stalls", ["F1: row", "F2:F5: =A2&B2&C2&D2&E2"]);
  expect(lineOf(text, "F2:F5 filled")).toContain(
    `, reading A "joined", B "stall", C "stallholder", D "hamlet" and 1 more column, and `,
  );
});
