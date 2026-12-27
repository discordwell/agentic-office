// ao check on the colour rules, drop-down lists and print settings of a sheet that has several: one that went is named
// though the others stay, and one that stands on in another form is not.
import { readFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { editedPart } from "./testing/book-part.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

interface Set {
  /** Rows above the heads. */
  readonly down?: number;
  readonly rules?: readonly (readonly [sqref: string, formula: string])[];
  readonly lists?: readonly (readonly [sqref: string, formula: string])[];
  /** Lists that name another sheet, as Excel 2010 keeps them apart from the others. */
  readonly apart?: readonly (readonly [sqref: string, formula: string])[];
  readonly name?: string;
}
const LOADS = [["L1", "Ash", 1240, 9, "yes"], ["L2", "Tin", 1060, 7, "no"], ["L3", "Salt", 1280, 11, "yes"]] as const;
/** Three loads under their heads, with the rules given. */
function loads({ down = 0, rules = [], lists = [], apart = [], name = "Kiln" }: Set): XSheet {
  const s = new XSheet(name);
  s.cols.push({ min: 1, max: 5, width: 14 });
  for (let r = 1; r <= down; r++) s.line(r, 1, [{ v: "Firings of the spring" }]);
  s.line(down + 1, 1, ["Load", "Glaze", "Heat", "Hours", "Ready"].map((v) => ({ v })));
  for (const [k, row] of LOADS.entries()) s.line(down + k + 2, 1, row.map((v) => ({ v })));
  s.conditional.push(...rules.map(([sqref, formula]) => ({ sqref, formula, dxf: { fill: "FFC7CE" } })));
  const list = ([sqref, formula1]: readonly [string, string]) => ({ sqref, type: "list" as const, formula1 });
  s.validations.push(...lists.map(list));
  s.x14Validations.push(...apart.map(list));
  return s;
}
/** Sheet "Kiln", and others beside it. */
function kiln(...sheets: readonly Set[]): string {
  const l = new XSheet("Lists");
  for (const [k, v] of ["yes", "no"].entries()) l.line(k + 1, 1, [{ v }]);
  return bookFile("Kiln.xlsx", [...sheets.map(loads), l]);
}
async function gone(now: string, was: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", was], { PATH: "" });
  return text.split("\n").filter((l) => / (?:is|are) gone/u.test(l));
}
const [HOT, SHORT, NOT] = [["C2:C4", "C2>1250"], ["D2:D4", "D2<8"], ["E2:E4", '$E2="no"']] as const;
const [GLAZE, READY] = [["B2:B4", '"Ash,Tin,Salt"'], ["E2:E4", "Lists!$A$1:$A$2"]] as const;

it("names a rule or a list that is gone where others of its sheet stay", async () => {
  const was = kiln({ rules: [HOT, SHORT, NOT], lists: [GLAZE], apart: [READY] });
  expect(await gone(kiln({ rules: [HOT, NOT], lists: [GLAZE], apart: [READY] }), was)).toEqual(['- sheet "Kiln": the colour rule "light red fill when D2<8" on D2:D4 is gone.']);
  expect(await gone(kiln({ rules: [HOT, SHORT, NOT], lists: [GLAZE] }), was)).toEqual(['- sheet "Kiln": the drop-down list on E2:E4 is gone.']);
});

it("says nothing of a list that went where its cells have the choices of another one now", async () => {
  const [glaze, ready] = [['"Ash,Tin,Salt"', "B2:B4"], ['"yes,no"', "E2:E4"]] as const;
  const was = kiln({ lists: [[glaze[1], glaze[0]], [ready[1], ready[0]]] });
  expect(await gone(kiln({ lists: [[`${glaze[1]} ${ready[1]}`, ready[0]]] }), was)).toEqual([]);
  expect(await gone(kiln({ lists: [[`B2:B3 ${ready[1]}`, ready[0]]] }), was)).toEqual(['- sheet "Kiln": the drop-down list on B2:B4 is gone.']);
});

it("names of several rules on the same cells the one that went, and not those that stay", async () => {
  // As Excel writes them: one block of cells with a rule after the other.
  const together = (...rules: Set["rules"] & {}): string => {
    const made = new Uint8Array(readFileSync(kiln({ rules })));
    return written("Kiln.xlsx", editedPart(made, "xl/worksheets/sheet1.xml", (x) => x.replaceAll('</conditionalFormatting><conditionalFormatting sqref="C2:C4">', "")));
  };
  expect(await gone(together(HOT), together(["C2:C4", "C2<900"], HOT))).toEqual(['- sheet "Kiln": the colour rule "light red fill when C2<900" on C2:C4 is gone.']);
});

it("tells one rule from the same on another column", async () => {
  const was = kiln({ rules: [["C2:C4", "C2=0"], ["D2:D4", "D2=0"]] });
  expect(await gone(kiln({ rules: [["C2:C4", "C2=0"]] }), was)).toEqual([expect.stringContaining(" on D2:D4 is gone.")]);
  expect(await gone(kiln({ rules: [["C2:D4", "C2=0"]] }), was)).toEqual([]);
});

it("says nothing of rules that moved with their rows, were split, grew or ask something else now", async () => {
  const was = kiln({ rules: [HOT, SHORT, NOT], lists: [GLAZE], apart: [READY] });
  expect(await gone(kiln({ down: 1, rules: [["C3:C5", "C3>1250"], ["D3:D5", "D3<8"], ["E3:E5", '$E3="no"']], lists: [["B3:B5", GLAZE[1]], ["E3:E5", READY[1]]] }), was)).toEqual([]);
  expect(await gone(kiln({ rules: [HOT, ["D2:D3", "D2<8"], ["D4:D40", "D4<8"], ["E2:E40", '$E2="no"']], lists: [GLAZE], apart: [READY] }), was)).toEqual([]);
  expect(await gone(kiln({ rules: [["C2:C4", "C2>1300"], SHORT, NOT], lists: [["B2:B4", '"Ash,Tin,Salt,Celadon"']], apart: [READY] }), was)).toEqual([]);
});

it("names a rule that went from one sheet where another has the same, and not one that moved there", async () => {
  const [spring, summer] = [{ rules: [HOT, NOT], lists: [GLAZE] }, { name: "Summer", rules: [HOT, NOT], lists: [GLAZE] }];
  expect(await gone(kiln(spring, { name: "Summer" }), kiln(spring, summer))).toEqual([expect.stringMatching(/^- sheet "Summer": the drop-down list on B2:B4 and 2 colour rules .* are gone\.$/u)]);
  expect(await gone(kiln({}, summer), kiln(spring, { name: "Summer" }))).toEqual([]);
});
