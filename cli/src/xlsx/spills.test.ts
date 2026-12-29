// A formula whose answer fills several cells is not written: the save gives a line to write in its place, and that line works.
import { afterEach, expect, test } from "vitest";
import { made } from "../../../calls/src/testing/sheets.ts";
import { removeCopies } from "../testing/files.ts";
import { saved, savedAgain } from "../testing/receipt.ts";

afterEach(removeCopies);
const LOG = made({ Log: [["Boat", "Fee"], ["Gig", 5], ["Punt", 3], ["Gig", 8], ["Skiff", 2]] });
const TO_FIX = "Not written, to fix:";

test("a formula of several cells is refused with a formula of one cell, filled down or along, that gives the same", async () => {
  const cases = [
    ["UNIQUE(A2:A5)", ["Gig", "Punt", "Skiff", ""]], ["SORT(B2:B5)", [2, 3, 5, 8]], ["SORT(B2:B5,1,-1)", [8, 5, 3, 2]], ["FILTER(A2:A5,B2:B5>3)", ["Gig", "Gig", "", ""]],
    ["SEQUENCE(3)", [1, 2, 3, null]], ["TRANSPOSE(A2:B2)", ["Gig", 5, null, null]], ["TRANSPOSE(A2:A5)", ["Gig", "Punt", "Gig", "Skiff"]], ["B2:B5*2", [10, 6, 16, 4]], ["COUNTIF(A2:A5,A2:A5)", [2, 1, 2, 1]],
  ] as const;
  for (const [formula, gives] of cases) {
    const r = await saved(LOG, { "sheets/Log.md": (l) => [...l, `D2: =${formula}`] });
    const line = /`(D2:[^`]*)`/u.exec(r.under(TO_FIX).join("\n"))?.[1] ?? "none given";
    const again = await savedAgain(r.path, { "sheets/Log.md": (l) => l.map((x) => (x.startsWith("D2: ") ? line : x)) });
    const at = line.startsWith("D2:G2") ? ["D2", "E2", "F2", "G2"] : ["D2", "D3", "D4", "D5"];
    expect([formula, r.exit, r.held("D2"), again.exit, at.map((a) => again.result(a))]).toEqual([formula, 1, null, 0, gives]);
  }
});

test("a lookup of several values, one that gives several cells and one whose ranges differ in length are not written", async () => {
  for (const formula of ["XLOOKUP(A2:A5,A2:A5,B2:B5)", 'XLOOKUP("Gig",A2:A5,A2:B5)', 'XMATCH("Gig",A2:B5)', 'XLOOKUP("Gig",A2:A5,B2:B4)']) {
    const r = await saved(LOG, { "sheets/Log.md": (l) => [...l, `D2: =${formula}`] });
    expect([formula, r.exit, r.held("D2"), r.under(TO_FIX).length]).toEqual([formula, 1, null, 1]);
  }
});

test("a formula ao cannot work out is written with no value stored, and the save says why", async () => {
  const r = await saved(LOG, { "sheets/Log.md": (l) => [...l, 'D2: =IF(ISNUMBER(SEARCH({"G","u"},A2)),1,0)'] });
  expect([r.exit, r.held("D2"), r.result("D2"), /1 formula cell holds no stored value now: .*Log!D2: SEARCH/u.test(r.receipt)]).toEqual([0, '=IF(ISNUMBER(SEARCH({"G","u"},A2)),1,0)', null, true]);
});
