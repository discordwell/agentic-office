// ao check on a table whose every row kept something between its columns, an amount at its number times its price, a
// week at three times the day, once a change of the one left some rows without it.
import { box } from "@agentic-office/bench/generator/pptx";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { isTold } from "@agentic-office/service/ao/check";
import { afterEach, describe, expect, it } from "vitest";
import { isSure } from "./check/turn-end.ts";
import { runAo } from "./cli.ts";
import { checkLines } from "./testing/check-lines.ts";
import { removeCopies, written } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const GIVEN = "or, if these figures were given so, leave them and name this in your reply.";
type Rows = readonly (readonly string[])[];

/** A deck of one slide that holds the rows as a table. */
const deck = (rows: Rows): Uint8Array =>
  smallDeck("Regatta", [{ layout: "Title Only", pieces: [titleOf("What we need"), { kind: "table", name: "Needs", box: box(1, 1.6, 11, 4), rows: rows.map((r) => [...r]) }] }]);
/** A sheet that holds them, each figure typed. */
function sheet(rows: Rows): Uint8Array {
  const s = new XSheet("Needs");
  rows.forEach((r, k) => s.line(k + 1, 1, r.map((v) => (/^[\d.]+$/u.test(v) ? { v: Number(v), s: { numFmt: v.includes(".") ? "0.00" : "0" } } : { v }))));
  return writeXlsx({ title: "Regatta", sheets: [s], names: [], date1904: false });
}

const NEEDS: Rows = [
  ["Item", "Number", "Each", "Cost"],
  ["Oar", "12", "38.50", "462.00"],
  ["Rowlock", "24", "6.25", "150.00"],
  ["Buoy", "3", "41.00", "123.00"],
  ["Rope", "8", "17.40", "139.20"],
];
/** The rows with these cells written anew, each by its row's first words and its column's heading. */
const having = (rows: Rows, ...cells: readonly (readonly [row: string, column: string, to: string])[]): Rows =>
  rows.map((r) => r.map((v, c) => cells.find(([row, column]) => row === r[0] && column === rows[0]?.[c])?.[2] ?? v));

const HIRE: Rows = [
  ["Boat", "Day", "Week"],
  ["Punt", "16.50", "49.50"],
  ["Skiff", "13.80", "41.40"],
  ["Canoe", "22.40", "67.20"],
  ["Dinghy", "56.50", "169.50"],
  ["Raft", "15.20", "45.60"],
  ["Barge", "190.00", "570.00"],
];

describe("ao check on what each row of a table kept", () => {
  it("names an amount that stayed as its number was changed, on a slide and in a workbook", async () => {
    const now = having(NEEDS, ["Buoy", "Number", "5"]);
    const said = `"123.00" was 3 times 41.00, and 5 times 41.00 makes 205.00. Put right the one that is wrong, ${GIVEN}`;
    expect(await checkLines(deck(now), deck(NEEDS))).toEqual([`- slide 1 ("Buoy | 5 | 41.00 | 123.00"): ${said}`]);
    const { text } = await runAo(["check", written("Needs.xlsx", sheet(now)), "--against", written("Needs.xlsx", sheet(NEEDS))], { PATH: "" });
    expect(text.split("\n").filter((l) => l.startsWith("- "))).toEqual([`- Needs!D4 ("Buoy | 5 | 41.00 | 123.00"): ${said}`]);
  });

  it("takes no rate from columns that were the same but for one row's last digit", async () => {
    const share: Rows = [["Use", "Town", "Trade"], ["Heating", "0.0530", "0.0535"], ["Cooling", "0.061", "0.061"], ["Light", "0.110", "0.110"], ["Tools", "0.070", "0.070"], ["Pumps", "0.065", "0.065"]];
    expect(await checkLines(deck(having(share, ["Cooling", "Trade", "0.072"], ["Tools", "Town", "0.081"])), deck(share))).toEqual([]);
  });

  it("writes what a rate makes with the point that the figures have", async () => {
    const share: Rows = [["Boat", "Town", "Trade"], ["Punt", "0.123", "0.246"], ["Skiff", "0.061", "0.122"], ["Canoe", "0.110", "0.220"], ["Dinghy", "0.175", "0.350"], ["Raft", "0.065", "0.130"], ["Barge", "0.087", "0.174"]];
    expect(await checkLines(deck(having(share, ["Skiff", "Town", "0.072"])), deck(share))).toEqual([expect.stringContaining(": 2 times 0.072 makes 0.144, not 0.122.")]);
  });

  it("names several such rows as one, by what the others keep", async () => {
    const now = having(NEEDS, ["Buoy", "Number", "5"], ["Oar", "Each", "40.00"], ["Rope", "Number", "9"], ["Rowlock", "Number", "20"]);
    expect(await checkLines(deck(now), deck(NEEDS))).toEqual([
      `- slide 1 ("Oar | 12 | 40.00 | 462.00"), slide 1 ("Rowlock | 20 | 6.25 | 150.00"), slide 1 ("Buoy | 5 | 41.00 | 123.00") and 1 more: "Cost" was "Number" times "Each" in all 4 rows that give them, and no longer is in 4: in the first, 12 times 40.00 makes 480.00, not 462.00. Put right the one that is wrong, ${GIVEN}`,
    ]);
  });

  it("names the rows of a list of prices that no longer keep a week at three days", async () => {
    const now = having(HIRE, ["Punt", "Day", "17.20"], ["Punt", "Week", "51.70"], ["Skiff", "Day", "14.40"], ["Skiff", "Week", "43.30"], ["Raft", "Day", "16.00"], ["Raft", "Week", "48.00"]);
    expect(await checkLines(deck(now), deck(HIRE))).toEqual([
      '- slide 1 ("Punt | 17.20 | 51.70") and slide 1 ("Skiff | 14.40 | 43.30"): "Week" was 3 times "Day" in all 6 rows that give them, and no longer is in 2: in the first, 3 times 17.20 makes 51.60, not 51.70. Work "Week" out again there, or, if the figures were given so, leave them and name this in your reply.',
    ]);
  });

  it.each([
    ["a row that did not keep it before", having(HIRE, ["Barge", "Week", "500.00"]), having(HIRE, ["Barge", "Week", "500.00"], ["Punt", "Day", "17.20"])],
    ["a week that was itself set to another price", HIRE, having(HIRE, ["Barge", "Week", "480.00"])],
    ["a list whose rows all have another rate now", HIRE, HIRE.map((r, k) => (k === 0 ? r : [r[0] ?? "", r[1] ?? "", (Number(r[1]) * 2.5).toFixed(2)])).map((r, k) => (k === 1 ? ["Punt", "18.00", "45.00"] : r))],
    ["three boats that were given a rate of their own", HIRE, having(HIRE, ["Punt", "Day", "18.00"], ["Punt", "Week", "45.00"], ["Raft", "Day", "16.00"], ["Raft", "Week", "40.00"], ["Barge", "Day", "200.00"], ["Barge", "Week", "500.00"])],
    ["a column that is headed otherwise now", HIRE, having(HIRE, ["Boat", "Week", "Weekend"], ["Punt", "Day", "17.20"])],
    ["a price with its tax that was rounded before the tax was added", HIRE.map((r, k) => (k === 0 ? ["Boat", "Net", "Gross"] : [r[0] ?? "", r[1] ?? "", (Number(r[1]) * 1.2).toFixed(2)])), HIRE.map((r, k) => (k === 0 ? ["Boat", "Net", "Gross"] : k === 1 ? ["Punt", "17.24", "20.69"] : [r[0] ?? "", r[1] ?? "", (Number(r[1]) * 1.2).toFixed(2)]))],
    ["small numbers that make one another by chance", [["Crew", "Won", "Lost"], ["Ash", "2", "4"], ["Elm", "3", "6"], ["Oak", "4", "8"], ["Yew", "5", "10"], ["Fir", "1", "2"]], [["Crew", "Won", "Lost"], ["Ash", "3", "4"], ["Elm", "3", "6"], ["Oak", "4", "8"], ["Yew", "5", "10"], ["Fir", "1", "2"]]],
  ] as const)("says nothing of %s", async (_, was, now) => {
    expect(await checkLines(deck(now), deck(was))).toEqual([]);
  });

  it("leaves a price where the price with its tax beside it was set to a lower rate, and names the one with tax where the price was changed", async () => {
    const taxed: Rows = [["Oars", "Price", "With tax"], ["Short", "240.00", "300.00"], ["Long", "310.00", "387.50"], ["Sculls", "185.00", "231.25"], ["Spare", "96.00", "120.00"], ["Child's", "72.00", "90.00"]];
    expect(await checkLines(deck(having(taxed, ["Long", "With tax", "356.50"])), deck(taxed))).toEqual([]);
    expect(await checkLines(deck(having(taxed, ["Long", "Price", "330.00"])), deck(taxed))).toEqual([expect.stringContaining('"With tax" was 1.25 times "Price" in all 5 rows that give them, and no longer is here: 1.25 times 330.00 makes 412.50, not 387.50.')]);
  });

  it("holds a turn for an amount left as it was, and says nothing that the reply says of a rate", () => {
    expect(isSure({ key: 'untrue sum of Cost|"Number" times "Each"|r3', rank: 1 })).toBe(true);
    const key = 'untrue rate Week|3 times "Day"|r1 r2';
    expect(isSure({ key, rank: 1 })).toBe(false);
    expect(isTold({ key }, "The list says a week is three times the day rate. After rounding, two of the six no longer match.")).toBe(true);
    expect(isTold({ key }, "Every day and week rate went up by 4.5%, rounded to 10p.")).toBe(false);
  });
});
