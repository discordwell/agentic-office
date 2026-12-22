// ao check on a workbook whose words quote what a formula came to before the change: a comment beside a list says the
// old total to the penny, and nothing in the workbook comes to it any more.
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

function dues(berths: number, comment: string, kept = 0): string {
  const s = new XSheet("Dues");
  s.line(1, 1, [{ v: "Item" }, { v: "Amount" }, { v: "Comment" }]);
  s.line(2, 1, [{ v: "Harbour dues" }, { v: 1200.5 }]);
  s.line(3, 1, [{ v: "Berth fees" }, { v: berths }]);
  s.line(4, 1, [{ v: "Dues in the year" }, { f: "SUM(B2:B3)", v: 1200.5 + berths }]);
  s.line(6, 1, [{ v: "Reserve" }, { v: 12 }, { v: comment }]);
  if (kept > 0) s.line(7, 1, [{ v: "Paid in" }, { v: kept }]);
  return bookFile("Dues.xlsx", [s]);
}
async function said(comment: string, kept = 0): Promise<string[]> {
  const { text } = await runAo(["check", dues(4508.68, comment, kept), "--against", dues(4208.04, comment, kept)], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it("names words that quote a total to the penny which only its formula gave and no longer gives", async () => {
  expect(await said("Taken to the harbour's own funds. Dues in the year £5408.54.")).toEqual([
    `- Dues!C6 ("Taken to the harbour's own funds. Dues in the year £5408.54."): it still says "5408.54", where Dues!B4 now says "5709.18". Write "£5709.18" there, unless it means another figure.`,
  ]);
  for (const meant of ["Dues in the year as approved by the board: £5408.54.", "Dues in the year at the end of August came to £5408.54.", "Dues in the year were £5408.54 when the berths were let."])
    expect(await said(meant)).toEqual([]);
  expect(await said("Taken to the harbour's own funds. Dues in the year £5408.54.", 5408.54)).toEqual([]);
});
