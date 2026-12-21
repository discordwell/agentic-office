// A lookup of the nearest value below, over whole columns or a range longer than its table, as a table of rates by
// amount is read: a save that changes the amount never stores a wrong figure for it, nor in the cells that read it. A
// cell ao cannot work out surely holds no stored value, and the receipt names it.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "./xlsx/layout.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Three amounts, each with its rate looked up by `rate`, and its fee; the rates by amount on a sheet of their own. */
function fees(rate: (cell: string) => string): XSheet[] {
  const orders = new XSheet("Orders");
  orders.line(1, 1, [{ v: "Amount" }, { v: "Rate" }, { v: "Fee" }]);
  [
    [1500, 0.15],
    [900, 0.1],
    [7000, 0.2],
  ].forEach(([amount = 0, r = 0], k) =>
    orders.line(k + 2, 1, [{ v: amount }, { f: rate(`A${k + 2}`), v: r }, { f: `A${k + 2}*B${k + 2}`, v: amount * r }]),
  );
  const rates = new XSheet("Rates");
  rates.line(1, 1, [{ v: "From" }, { v: "Rate" }]);
  [
    [0, 0.1],
    [1000, 0.15],
    [5000, 0.2],
    [20000, 0.3],
  ].forEach(([from = 0, r = 0], k) => rates.line(k + 2, 1, [{ v: from }, { v: r }]));
  return [orders, rates];
}

/** What B2 and C2 store in the saved file, null for nothing. */
function stored(file: string): (number | string | null)[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  return [2, 3].map((col) => {
    const c = m.model.sheets[0]?.cells.get(2, col)?.cached ?? null;
    return c === null ? null : c.kind === "number" ? c.n : JSON.stringify(c);
  });
}

describe("a rate looked up over a range longer than its table", () => {
  it.each([
    ["VLOOKUP over whole columns", (c: string) => `VLOOKUP(${c},Rates!A:B,2,TRUE)`],
    ["LOOKUP over fifty rows", (c: string) => `LOOKUP(${c},Rates!A2:A50,Rates!B2:B50)`],
    ["INDEX of MATCH over fifty rows", (c: string) => `INDEX(Rates!B2:B50,MATCH(${c},Rates!A2:A50,1))`],
  ])("%s is stored right or not at all once the amount changes", async (_, rate) => {
    const file = bookFile("Fees.xlsx", fees(rate));
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    const sheet = join(`${file}.ao`, "sheets", "Orders.md");
    writeFileSync(sheet, readFileSync(sheet, "utf8").replace("1500", "1600"));
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit, saved.text).toBe(0);
    const [b2, c2] = stored(file);
    expect([null, 0.15]).toContain(b2);
    expect([null, 240]).toContain(c2);
    if (b2 === null) expect(saved.text).toMatch(/no stored value now: [^\n]*Orders!B2/u);
  });
});
