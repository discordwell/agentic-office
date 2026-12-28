// LOOKUP, VLOOKUP, HLOOKUP and MATCH of the nearest match over a range longer than its data, a whole column or a
// table with empty rows for more, as Excel works them out: past the empty cells, past a heading above the numbers,
// and with no match for a text looked for among numbers. The save stored 0 from the last empty row, or the last
// row's number, in cells Excel had stored right.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

type Value = number | string;
/** Each formula of column B over the weight in B1: what Excel gives for 25, for 60 and, left out of the test where it is
 * null, for the text "n/a". */
const FORMULAS: readonly [string, Value, Value, Value | null][] = [
  ["LOOKUP(B1,Ferrules!A5:A50,Ferrules!B5:B50)", 8, 13, "#N/A"],
  ["LOOKUP(B1,Ferrules!A:A,Ferrules!B:B)", 8, 13, null],
  ["VLOOKUP(B1,Ferrules!A5:B50,2,TRUE)", 8, 13, "#N/A"],
  ["VLOOKUP(B1,Ferrules!$A$5:$B$50,2)", 8, 13, "#N/A"],
  ["MATCH(B1,Ferrules!A5:A50,1)", 3, 5, "#N/A"],
  ["INDEX(Ferrules!B5:B50,MATCH(B1,Ferrules!A5:A50))", 8, 13, "#N/A"],
  ["HLOOKUP(B1,Ferrules!D1:Z2,2)", "mid", "far", "#N/A"],
  ['IFERROR(VLOOKUP(B1,Ferrules!A5:B50,2,TRUE),"ask")', 8, 13, "ask"],
  ["VLOOKUP(B1,Ferrules!A5:B7,2,TRUE)", 8, 8, "#N/A"],
];

/** "Ferrules": a title, a heading in row 4, weights 0, 10, 20, an empty row and 50 with prices; bands in row 1. */
function book(): string {
  const list = new XSheet("Ferrules");
  list.line(1, 1, [{ v: "Ferrules" }, null, null, { v: 0 }, { v: 5 }, { v: 40 }]);
  list.line(2, 4, [{ v: "near" }, { v: "mid" }, { v: "far" }]);
  list.line(4, 1, [{ v: "From" }, { v: "Price" }]);
  for (const [row, from, price] of [[5, 0, 3], [6, 10, 5], [7, 20, 8], [9, 50, 13]] as const)
    list.line(row, 1, [{ v: from }, { v: price }]);
  const order = new XSheet("Order");
  order.line(1, 1, [{ v: "Weight" }, { v: 25 }]);
  FORMULAS.forEach(([f, v], k) => order.put(k + 3, 2, { f, v }));
  return bookFile("Heft.xlsx", [order, list]);
}

/** What the file stores in B3 and down, "(none)" where a formula has no stored value. */
function stored(file: string, rows: number): Value[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  return Array.from({ length: rows }, (_, k) => {
    const v = m.model.sheets[0]?.cells.get(k + 3, 2)?.cached;
    if (v?.kind === "number") return v.n;
    return v?.kind === "text" ? v.s : v?.kind === "error" ? v.e : "(none)";
  });
}

async function savedWith(file: string, sheet: string, change: (text: string) => string): Promise<string> {
  const path = join(`${file}.ao`, `sheets/${sheet}.md`);
  const was = readFileSync(path, "utf8");
  expect(change(was)).not.toBe(was);
  writeFileSync(path, change(was));
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit, saved.text).toBe(0);
  return saved.text;
}

it("stores the nearest match of a list with empty cells under and inside it, for each weight typed", async () => {
  const file = book();
  await runAo(["open", file], NO_RENDERER);
  const text = await savedWith(file, "Order", (t) => t.replace(/^(B1: |.*Weight \| )25\b/mu, "$160"));
  expect(stored(file, FORMULAS.length)).toEqual(FORMULAS.map(([, , at60]) => at60));
  expect(text).not.toMatch(/ao's own working/u);
  await savedWith(file, "Order", (t) => t.replace(/^(B1: |.*Weight \| )60\b/mu, "$1n/a"));
  const now = stored(file, FORMULAS.length);
  expect(now).toEqual(FORMULAS.map(([, , , atText], k) => atText ?? now[k]));
});

it("stores it for a formula written in the save, over a list the save makes longer", async () => {
  const file = book();
  await runAo(["open", file], NO_RENDERER);
  await savedWith(file, "Ferrules", (t) => `${t.trimEnd()}\nA10: 58\nB10: 21\n`);
  await savedWith(file, "Order", (t) => `${t.trimEnd()}\nB3: =LOOKUP(59,Ferrules!A:A,Ferrules!B:B)\n`.replace(/^B3: =LOOKUP\(B1.*\n/mu, ""));
  expect(stored(file, 1)).toEqual([21]);
});
