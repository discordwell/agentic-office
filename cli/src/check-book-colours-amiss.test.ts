// ao check on colour rules, drop-down lists and entry rules that Excel takes without a word and that colour, offer or
// refuse the wrong things; and nothing for their right neighbours.
import { afterEach, expect, it } from "vitest";
import { writeXlsx, XSheet, type XStyle } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { withPart } from "./testing/book-part.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const JOBS = [["Skiff", "Open", 47_910, 120, 0.42], ["Gig", "Closed", 47_889, 65, 0.81], ["Punt", "Late", 47_867, 30, 0.15], ["Barge", "Open", 47_939, 95, 0.66], ["Canoe", "Closed", 47_915, 25, 0.93]] as const;
/** Sheet "Jobs": five boats in A2:E6 with their state, due day, cost and share done, a total of D in row 7 where asked, and the rules after them. */
function jobs(rules: string, total = false): string {
  const s = new XSheet("Jobs");
  s.line(1, 1, ["Boat", "State", "Due", "Cost", "Done"].map((v) => ({ v, s: { font: { bold: true } } })));
  const looks: (XStyle | undefined)[] = [undefined, undefined, { numFmt: "d mmm yyyy" }, undefined, { numFmt: "0%" }];
  for (const [k, row] of JOBS.entries()) s.line(k + 2, 1, row.map((v, c) => { const look = looks[c]; return look === undefined ? { v } : { v, s: look }; }));
  if (total) s.line(7, 1, [{ v: "Total" }, null, null, { f: "SUM(D2:D6)", v: 335 }]);
  const lists = new XSheet("Lists");
  for (const [k, v] of ["States", "Open", "Closed", "Late", "Paid"].entries()) lists.line(k + 1, 1, [k === 0 ? { v, s: { font: { bold: true } } } : { v }]);
  const bytes = writeXlsx({ title: "Jobs", sheets: [s, lists], names: [], date1904: false });
  return written("Jobs.xlsx", withPart(bytes, "xl/worksheets/sheet1.xml", "</sheetData>", `</sheetData>${rules}`));
}
const colour = (sqref: string, ...rules: readonly [head: string, body: string][]): string =>
  `<conditionalFormatting sqref="${sqref}">${rules.map(([head, body], k) => `<cfRule ${head} priority="${k + 1}">${body}</cfRule>`).join("")}</conditionalFormatting>`;
const by = (operator: string, to: string): [string, string] => [`type="cellIs" operator="${operator}"`, `<formula>${to}</formula>`];
const when = (formula: string): [string, string] => ['type="expression"', `<formula>${formula}</formula>`];
const filled = (look: number, [head, body]: [string, string]): [string, string] => [`dxfId="${look}" ${head}`, body];
const SCALE: [string, string] = ['type="colorScale"', '<colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFFFFFFF"/><color rgb="FFF8696B"/></colorScale>'];
const entry = (sqref: string, head: string, formula: string): string => `<dataValidations count="1"><dataValidation ${head} allowBlank="1" showErrorMessage="1" sqref="${sqref}"><formula1>${formula}</formula1></dataValidation></dataValidations>`;

async function said(now: string, was?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(was === undefined ? [] : ["--against", was])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ") && /rule|list/u.test(l));
}

it.each([
  ["shares held against a whole number", colour("E2:E6", by("greaterThan", "50")), "the colour rule of E2:E6: it holds shares against 50, and a cell that shows 42% holds 0.42: it colours none. Write 50%, or 0.5."],
  ["figures held against a text", colour("E2:E6", by("lessThan", '"80%"')), 'the colour rule of E2:E6: it holds figures against "80%", a text for its quotation marks, and any text is more than any figure: it colours every one. Write 80% without them.'],
  ["a day typed bare", colour("C2:C6", by("lessThan", "2031-02-01")), "the colour rule of C2:C6: it takes 2031-02-01 for a sum, which comes to 2028 and is a day in 1905. Write DATE(2031,2,1) for it."],
  ["a rule for the row whose column moves along", colour("A2:E6", when('B2="Late"')), 'the colour rule of A2:E6: its formula, `B2="Late"`, moves along with the columns: A is coloured by B, B by C, and E by F, which is empty. Write `$B2="Late"`.'],
  ["empty rows that count as overdue", colour("C2:C20", when("C2&lt;TODAY()")), 'the colour rule of C2:C20: it colours the 14 empty rows under the list too, 7 to 20: an empty cell counts as 0, which is before any day. Write `AND(C2<>"",C2<TODAY())`.'],
  ["empty rows that no state closes", colour("A2:E20", when('AND($C2&lt;TODAY(),$B2&lt;&gt;"Closed")')), 'Write `AND($C2<>"",$C2<TODAY(),$B2<>"Closed")`.'],
  ["a heading among the figures", colour("D1:D6", by("greaterThan", "50")), 'the colour rule of D1:D6: it colours the heading "Cost" too, as any text is more than a figure. Set it on D2:D6.'],
  ["a colour that another takes first", colour("E2:E6", filled(0, by("greaterThanOrEqual", "0.3")), filled(1, by("greaterThanOrEqual", "0.8"))), 'never shows, since "'],
  ["a word the cells write otherwise", colour("B2:B6", by("equal", '"Close"')), 'the colour rule of B2:B6: it asks for "Close", and the cells of B say "Closed": it colours none of these. Write "Closed" in the rule.'],
  ["a word that the drop-down does not offer", colour("B2:B6", by("equal", '"Overdue"')) + entry("B2:B6", 'type="list"', '"Open,Closed,Late"'), 'the colour rule of B2:B6: it asks for "Overdue", which no cell of B says and their drop-down does not offer (Open, Closed, Late): it never colours. Ask for one of "Open", "Closed" and "Late", or offer "Overdue" there.'],
  ["a list whose cells move down", entry("B2:B20", 'type="list"', "Lists!A2:A5"), "the drop-down list of B2:B20: the cells of its choices, Lists!A2:A5, are typed without `$` and move down with each row: B3 offers Lists!A3:A6, and so on down. Write `Lists!$A$2:$A$5`."],
  ["a list with its heading", entry("B2:B20", 'type="list"', "Lists!$A$1:$A$5"), 'the drop-down list of B2:B20: it offers "States", the heading over its choices in Lists!A1, as one of them. Begin it at Lists!$A$2.'],
  ["a list that stops short", entry("B2:B20", 'type="list"', "Lists!$A$2:$A$4"), 'the drop-down list of B2:B20: it leaves out "Paid", which stands right under its choices in Lists!A5. End it at Lists!$A$5, unless the list is to stop there.'],
  ["an entry held against a bare day", entry("C2:C20", 'type="date" operator="greaterThan"', "2031-01-01"), "the entry rule of C2:C20: it takes 2031-01-01 for a sum, which comes to 2029 and is a day in 1905. Write DATE(2031,1,1) for it."],
  ["an entry judged by the row above", entry("D2:D20", 'type="custom"', "ISNUMBER(D1)"), "the entry rule of D2:D20: its formula, `ISNUMBER(D1)`, is read for row 2, the first of its cells, so each entry is judged by the row above it. Write `ISNUMBER(D2)`."],
])("names %s", async (_what, rules, line) => {
  expect(await said(jobs(rules))).toEqual([expect.stringContaining(line)]);
  expect(await said(jobs(rules), jobs(rules))).toEqual([]);
});

it("takes the first choice for the heading over the others only where it stands on top of them or looks like one", async () => {
  const s = new XSheet("Dues");
  s.line(1, 1, ["Punt", "Paid"].map((v) => ({ v })));
  ["Tern", "Alder", "Heron"].forEach((v, k) => s.line(k + 2, 1, [{ v }]));
  const paid = async (over: string, first: XStyle | undefined): Promise<string[]> => {
    const lists = new XSheet("Lists");
    [over, "Paid", "Part paid", "Not paid"].forEach((v, k) => v !== "" && lists.line(k + 1, 1, [k === 1 && first !== undefined ? { v, s: first } : { v }]));
    const bytes = writeXlsx({ title: "Dues", sheets: [s, lists], names: [], date1904: false });
    return said(written("Dues.xlsx", withPart(bytes, "xl/worksheets/sheet1.xml", "</sheetData>", `</sheetData>${entry("B2:B4", 'type="list"', "Lists!$A$2:$A$4")}`)));
  };
  expect(await paid("Payment", undefined)).toEqual([]);
  const line = expect.stringContaining('it offers "Paid", the heading over its choices in Lists!A2, as one of them. Begin it at Lists!$A$3.');
  expect(await paid("", undefined)).toEqual([line]);
  expect(await paid("Choices", { font: { bold: true } })).toEqual([line]);
});

it("names a scale that takes the total for one of the figures", async () => {
  expect(await said(jobs(colour("D2:D7", SCALE), true))).toEqual([
    '- sheet "Jobs", the colour rule of D2:D7: its colour scale takes the total in row 7 for one figure among the others: it stands at the top and the others look much alike. Set it on D2:D6.',
  ]);
  expect(await said(jobs(colour("D2:D6", SCALE), true))).toEqual([]);
});

it.each([
  ["shares against a share", colour("E2:E6", by("greaterThan", "0.5"))],
  ["the narrower colour first", colour("E2:E6", filled(1, by("greaterThanOrEqual", "0.8")), filled(0, by("greaterThanOrEqual", "0.3")))],
  ["a day of its own", colour("C2:C6", by("lessThan", "DATE(2031,2,1)"))],
  ["a rule for the row", colour("A2:E6", when('$B2="Late"'))],
  ["a rule that leaves empty rows out", colour("C2:C20", when('AND(C2&lt;&gt;"",C2&lt;TODAY())'))],
  ["empty rows taken out by a rule before it", colour("C2:C20", ['type="containsBlanks" stopIfTrue="1"', "<formula>LEN(TRIM(C2))=0</formula>"], when("C2&lt;TODAY()"))],
  ["a rule for low figures that ends with the list", colour("D2:D6", by("lessThan", "50"))],
  ["a state that the drop-down offers and no row has yet", colour("B2:B6", by("equal", '"Opened"')) + entry("B2:B6", 'type="list"', '"Open,Opened,Closed,Late"')],
  ["a number that no row has yet", colour("A2:A6", by("equal", '"Gig 2"'))],
  ["a rule for a state that is still to come", colour("B2:B6", by("equal", '"Overdue"'))],
  ["a list of the cells beside it in its row", entry("F2:F6", 'type="list"', "$A2:$B2")],
  ["the cells of a list held fast", entry("B2:B20", 'type="list"', "Lists!$A$2:$A$5")],
  ["a day by its function", entry("C2:C20", 'type="date" operator="greaterThan"', "DATE(2031,1,1)")],
  ["a rule that asks for the row above to be filled", entry("A3:A40", 'type="custom"', 'A2&lt;&gt;""')],
  ["the same by its length", entry("A3:A40", 'type="custom"', "LEN($A2)&gt;0")],
  ["a rule for its own row", entry("D2:D20", 'type="custom"', "ISNUMBER(D2)")],
])("says nothing of %s", async (_what, rules) => {
  expect(await said(jobs(rules))).toEqual([]);
});
