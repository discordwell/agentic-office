// The figures a save moved without writing them: the receipt names first the one a reader looks at, a total or an
// answer at the end of what follows from the change, with its label, its value before and after; then the figures it is
// worked out from, nearest first; and counts the rest. A list's helper column stood there and the total was not named.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

type Edit = readonly [path: string, from: string | RegExp, to: string];

/** What the save of `edits` to a book of `sheets` says of the figures it did not write. */
async function moved(sheets: readonly XSheet[], ...edits: readonly Edit[]): Promise<string> {
  const file = bookFile("Hire.xlsx", sheets);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  for (const [path, from, to] of edits) {
    const at = join(`${file}.ao`, path);
    const was = readFileSync(at, "utf8");
    const now = was.replace(from, to);
    expect(now).not.toBe(was);
    writeFileSync(at, now);
  }
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(0);
  const lines = r.text.split("\n").filter((l) => / changed value/u.test(l));
  expect(lines.length).toBeLessThan(2);
  return lines[0] ?? "";
}

const RENTERS = ["Quince", "Medlar", "Damson"];

/** Six bills of 100 to 600 for three renters, two of them paid, what is open of each, and what each renter owes. */
function bills(): XSheet[] {
  const [bill, paid, open, owed] = [new XSheet("Bills"), new XSheet("Paid"), new XSheet("Open"), new XSheet("Owed")];
  bill.line(1, 1, [{ v: "Bill" }, { v: "Renter" }, { v: "Amount" }]);
  paid.line(1, 1, [{ v: "Bill" }, { v: "Paid" }, { v: "How" }]);
  [100, 60, 80, 60].forEach((v, k) => paid.line(k + 2, 1, [{ v: k === 0 ? "K-1" : "K-2" }, { v }, { v: "cash" }]));
  open.line(1, 1, [{ v: "Bill" }, { v: "Renter" }, { v: "Paid" }, { v: "Open" }]);
  for (let k = 1; k <= 6; k++) {
    const [r, renter, done] = [k + 1, RENTERS[(k - 1) % 3] ?? "", k <= 2 ? k * 100 : 0];
    bill.line(r, 1, [{ v: `K-${k}` }, { v: renter }, { v: k * 100 }]);
    open.line(r, 1, [
      { f: `Bills!A${r}`, v: `K-${k}` },
      { f: `Bills!B${r}`, v: renter },
      { f: `SUMIFS(Paid!$B:$B,Paid!$A:$A,A${r})`, v: done },
      { f: `Bills!C${r}-C${r}`, v: k * 100 - done },
    ]);
  }
  owed.line(1, 1, [{ v: "Renter" }, { v: "Owed" }]);
  RENTERS.forEach((v, k) =>
    owed.line(k + 2, 1, [{ v }, { f: `SUMIFS(Open!$D$2:$D$7,Open!$B$2:$B$7,A${k + 2})`, v: [400, 500, 900][k] ?? 0 }]),
  );
  owed.line(5, 1, [{ v: "Total" }, { f: "SUM(B2:B4)", v: 1800 }]);
  return [bill, paid, open, owed];
}

const PAID: Edit = ["sheets/Paid.md", /\n(5 \| .*)/u, "\n$1\n+ | K-4 | 150 | cash\n+ | K-5 | 50 | cash"];

/** Hours a shed was hired at one rate, each with its pay; the pay's total and each row's share of it. */
function sheds(rows: number, more: (s: XSheet, total: number) => void = () => undefined): XSheet[] {
  const [s, rate] = [new XSheet("Sheds"), new XSheet("Rate")];
  rate.line(1, 1, [{ v: "Rate" }, { v: 10 }]);
  s.line(1, 1, [{ v: "Shed" }, { v: "Hours" }, { v: "Pay" }, { v: "Share" }]);
  const all = (rows * (rows + 1)) / 2;
  for (let k = 1; k <= rows; k++)
    s.line(k + 1, 1, [
      { v: `Shed ${k}` },
      { v: k },
      { f: `B${k + 1}*Rate!$B$1`, v: k * 10 },
      { f: `C${k + 1}/$C$${rows + 2}`, v: k / all },
    ]);
  s.put(rows + 2, 1, { v: "Total" });
  s.put(rows + 2, 3, { f: `SUM(C2:C${rows + 1})`, v: all * 10 });
  more(s, rows + 2);
  return [s, rate];
}

describe("the figures a save moved without writing them", () => {
  it("are named from the total at the end back to what it is worked out from", async () => {
    // K-4 is Quince's and K-5 Medlar's: 150 and 50 less owed, 200 in all.
    expect(await moved(bills(), PAID)).toBe(
      '- 7 changed value: Owed!B5 1800 → 1600 ("Total"), Owed!B2 400 → 250 ("Quince"), Owed!B3 500 → 450 ("Medlar"), Open!D5 400 → 250 ("K-4"), and 3 more',
    );
  });

  it("begin with a total that each row's share is worked out from", async () => {
    const line = await moved(sheds(9), ["sheets/Sheds.md", /\| 9 \|/u, "| 19 |"]);
    expect(line).toMatch(/changed value: Sheds!C11 450 → 550 \("Total"\), /u);
  });

  it("begin with a total that a check still finds right", async () => {
    const checked = sheds(9, (s, total) => {
      s.put(total + 2, 1, { v: "Check" });
      s.put(total + 2, 3, { f: `C${total}-SUM(C2:C10)`, v: 0 });
    });
    expect(await moved(checked, ["sheets/Rate.md", /10/u, "20"])).toMatch(
      /^- 10 changed value: Sheds!C11 450 → 900 \("Total"\), /u,
    );
  });

  it("are named on a sheet the same save renames, by its new name", async () => {
    expect(await moved(bills(), PAID, ["book.md", "Owed", "Still owed"])).toMatch(
      /^- 7 changed value: 'Still owed'!B5 1800 → 1600 \("Total"\), /u,
    );
  });
});

it("a figure of a table by month beside a list is called by its month, and not by the words of the list's row", async () => {
  const s = new XSheet("Loads");
  const [day, month] = [{ numFmt: "d mmm yyyy" }, { numFmt: "mmm yyyy" }] as const;
  s.line(1, 1, ["Day", "Boat", "Tons"].map((v) => ({ v })));
  s.line(1, 5, [{ v: "Month" }, { v: "Tons" }]);
  ["Skiff", "Barge", "Punt", "Gig", "Canoe"].forEach((v, k) => s.line(k + 2, 1, [{ v: 47860 + k * 25, s: day }, { v }, { v: 12 + k }]));
  [47849, 47880].forEach((v, k) => s.line(k + 2, 5, [{ v, s: month }, { f: `SUMIFS($C:$C,$A:$A,">="&E${k + 2},$A:$A,"<"&EDATE(E${k + 2},1))` }]));
  const { text } = await runAo(["check", bookFile("Loads.xlsx", [s]), "--values"], { PATH: "" });
  expect(text.split("\n")[0]).toBe('Stored the values of 2 formulas: 2 had none: Loads!F2 "" → 12 ("Jan 2031"), Loads!F3 "" → 13 ("Feb 2031").');
});
