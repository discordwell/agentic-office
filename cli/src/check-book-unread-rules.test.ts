// ao check on a workbook a program wrote: a drop-down that offers nothing and a colour rule that never colours, each
// with what it lacks; and nothing for those that work.
import { afterEach, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { withPart } from "./testing/book-part.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** Sheet "Skiffs", three boats with their state in column C, and the rules after its rows. */
function skiffs(rules: string, name = "Skiffs"): string {
  const s = new XSheet(name);
  s.line(1, 1, [{ v: "Boat" }, { v: "Metres" }, { v: "State" }]);
  for (const [k, name] of ["Dabchick", "Teal", "Smew"].entries()) s.line(k + 2, 1, [{ v: name }, { v: 4 + k }, { v: "afloat" }]);
  const names = [{ name: "States", formula: `${name}!$C$2:$C$4` }];
  const bytes = writeXlsx({ title: "Skiffs", sheets: [s], names, date1904: false });
  return written("Skiffs.xlsx", withPart(bytes, "xl/worksheets/sheet1.xml", "</sheetData>", `</sheetData>${rules}`));
}
const list = (choices: string): string => `<dataValidations count="1"><dataValidation type="list" allowBlank="1" sqref="C2:C9"><formula1>${choices}</formula1></dataValidation></dataValidations>`;
const colour = (rule: string, formula: string): string => `<conditionalFormatting sqref="C2:C4"><cfRule ${rule} priority="1"><formula>${formula}</formula></cfRule></conditionalFormatting>`;
const EQUAL = 'type="cellIs" operator="equal"';

async function findings(rules: string, old?: string): Promise<string[]> {
  const [now, was] = [skiffs(rules), old === undefined ? undefined : skiffs(old)];
  const { text } = await runAo(["check", now, ...(was === undefined ? [] : ["--against", was])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it.each([
  ["choices without their quotes", list("afloat,ashore,sold"), 'C2:C9: the choices of its drop-down, afloat,ashore,sold, stand in the file without double quotes, so it offers none. Write them as "afloat,ashore,sold", with the quotes in the file.'],
  ["a list on a sheet that is not there", list("Lists!$A$1:$A$3"), "C2:C9: its drop-down reads the sheet Lists, which the workbook has not, so it offers no choice. Name a sheet that is there."],
  ["a list under a name nobody defined", list("Berths"), "C2:C9: its drop-down reads the name Berths, which the workbook has not, so it offers no choice. Put it in double quotes where the text Berths is meant, or name the cells it stands for."],
  ["a colour for a text without its quotes", colour(EQUAL, "sold"), "C2:C4: its colour rule reads the name sold, which the workbook has not, so it colours nothing. Put it in double quotes where the text sold is meant, or name the cells it stands for."],
  ["a colour by a formula left open", colour('type="expression"', "AND(B2&gt;4"), "C2:C4: its colour rule holds no formula: =AND(B2>4 is no formula Excel reads (an unclosed ( or { at character 9), so it colours nothing. Mend the formula."],
])("names %s", async (_what, rules, line) => {
  expect(await findings(rules)).toEqual([`- sheet "Skiffs", ${line}`]);
  expect(await findings(rules, rules)).toEqual([]);
});

it.each([
  ["choices in quotes", list('"afloat,ashore,sold"')],
  ["cells, with an equals sign or not", list("=$C$2:$C$4")],
  ["a name of the workbook", list("States")],
  ["a list made by a function", list('OFFSET($C$2,0,0,COUNTA($C$2:$C$9),1)')],
  ["a text in quotes to colour", colour(EQUAL, '"sold"')],
  ["a formula to colour by, with an equals sign", colour('type="expression"', "=$B2&gt;4")],
])("says nothing of %s", async (_what, rules) => {
  expect(await findings(rules)).toEqual([]);
});

it("says nothing of one that stood there under the sheet's old name", async () => {
  const { text } = await runAo(["check", skiffs(list("Berths"), "Boats"), "--against", skiffs(list("Berths"))], { PATH: "" });
  expect(text).not.toContain("Berths");
});
