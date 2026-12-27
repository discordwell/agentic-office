// ao check on a workbook a program wrote: a formula Excel cannot read, a function or a name that nobody has, named with
// their cells; and nothing for what Excel does read, or for one whose value a program worked out.
import { afterEach, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { TurnEnd } from "./check/turn-end.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

async function findings(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ") && !/no stored value|a stored value/u.test(l));
}

/** Sheets "Kegs", four taps with the litres each poured, and "Cellar Book"; in column D of the first the formulas given, from row 2. */
function kegs(value: number | undefined, ...formulas: readonly string[]): XSheet[] {
  const s = new XSheet("Kegs");
  s.line(1, 1, [{ v: "Tap" }, { v: "Litres" }]);
  for (const [k, name] of ["Porter", "Mild", "Stout", "Cider"].entries()) s.line(k + 2, 1, [{ v: name }, { v: 30 + 11 * k }]);
  for (const [k, f] of formulas.entries()) s.put(k + 2, 4, value === undefined ? { f } : { f, v: value });
  const other = new XSheet("Cellar Book");
  other.line(1, 1, [{ v: "Kegs in" }, { v: 9 }]);
  return [s, other];
}
const book = (...formulas: readonly string[]): string => bookFile("Kegs.xlsx", kegs(undefined, ...formulas));

it.each([
  ["SUM(B2:B5", "=SUM(B2:B5 is no formula Excel reads (an unclosed ( or { at character 10)"],
  ["B2**2", "=B2**2 is no formula Excel reads (an operator or a sign with no value before it at character 4)"],
  ["ABS(B2,B3)", "=ABS(B2,B3) gives ABS 2 arguments, where it takes 1 argument"],
  ["B2*Cellar Book!B1", "=B2*Cellar Book!B1 is no formula Excel reads (a sheet's name with a space and no quotes at character 11)"],
])("names a formula Excel cannot read, %s, with the reason", async (formula, said) => {
  const line = `- sheet "Kegs", D2: ${said}. Mend the formula.`;
  expect(await findings(book(formula))).toEqual([line]);
  expect(await findings(book(formula), book())).toEqual([line]);
});

it("names a function Excel does not have, and the names the workbook does not, each kind in one line", async () => {
  expect(await findings(book("SUMM(B2:B5)", "ARRAYFORMULA(B2:B5*2)", 'IF(B2>40,Plenty,Low)&" "&A2', "B2*Rate"))).toEqual([
    '- sheet "Kegs", D2 to D3: Excel shows #NAME?, as it has no function SUMM or ARRAYFORMULA. Write it with the functions Excel has.',
    '- sheet "Kegs", D4 to D5: Excel shows #NAME?, as the workbook has no name or table Plenty, Low or Rate. Name the cells they stand for, or put each in double quotes where a text is meant.',
  ]);
});

it("names one that a program gave the 0 it writes for every formula", async () => {
  const file = bookFile("Kegs.xlsx", kegs(0, "SUMM(B2:B5)", "SUM(B2:B5)"));
  expect((await findings(file)).filter((l) => l.includes("#NAME?"))).toHaveLength(1);
});

it("says nothing of what Excel reads: an argument left out, a union, a name of the workbook, a formula's own names, a link's text, an equals sign", async () => {
  const names = [{ name: "Rate", formula: "Kegs!$B$2" }];
  const formulas = ["SUM(B2:B5,)", "SUM((B2,B4))", "B2*rate", "_xlfn.LET(_xlpm.x,B2,_xlpm.x*2)", 'HYPERLINK("#Cellar Book!B1","The book")', "'Cellar Book'!B1*DATEDIF(1,40,\"d\")", "sum(B2:B5)", "+B2-TRUE", "=SUM(B2:B5)"];
  const file = written("Kegs.xlsx", writeXlsx({ title: "Kegs", sheets: kegs(undefined, ...formulas), names, date1904: false }));
  // Excel reads the link's formula; the click is another matter (book-links.ts).
  expect(await findings(file)).toEqual([expect.stringContaining('D6: its link names the sheet "Cellar Book" without the quotation marks')]);
});

it("says nothing of one whose value a program worked out, or that the old file holds so too", async () => {
  expect(await findings(bookFile("Kegs.xlsx", kegs(174, "ADDIN.POURED(B2:B5)")))).toEqual([]);
  expect(await findings(book("SUMM(B2:B5)", "SUM(B2:B5)"), book("SUMM(B2:B5)"))).toEqual([]);
});

it("holds the end of any model's turn for each", () => {
  const found = (key: string): { key: string; at: string; seen: string; fix: string; rank: 1 } => ({ key, at: "", seen: "", fix: "", rank: 1 });
  const end = new TurnEnd("a-large-model");
  for (const key of ["unread formula sheet \"Kegs\", D2", "unknown name SUMM"]) expect(end.isHeldFor("Kegs.xlsx", [found(key)]), key).toBe(true);
});

it("says nothing of a name or a function that the old file held no better, with the error stored, or of one of another file's", async () => {
  expect(await findings(book("B2*Rate"), bookFile("Kegs.xlsx", kegs(174, "B2*Rate")))).toEqual([]);
  expect(await findings(book("[1]!POURED(B2:B5)"))).toEqual([]);
});
