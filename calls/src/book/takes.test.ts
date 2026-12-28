// Rules for what cells take: written as Excel writes them, told by `read` in the words the edit takes, and held against what stands in the cells by `check`.
import { expect, test } from "vitest";
import { change, check, compare, read, type BookEdit, type CellTakes } from "../index.ts";
import { book, DAY, partsOf } from "../testing/book.ts";

const HIRES = book([{ name: "Hires", rows: [["Boat", "Hours", "Day", "Code", null, 12], ["Gig", 3, { v: 46480, s: DAY }, "AB1"], ["Punt", 14, { v: 46900, s: DAY }, "AB1"], ["Skiff", 2.5, "soon", "CD2 again"]] }]);
async function made(file: Uint8Array, ...edits: BookEdit[]): Promise<Uint8Array> {
  const r = await change(file, edits, { author: "Ann Teal" });
  if (!r.ok) throw new Error(JSON.stringify(r));
  const again = await compare(file, r.file);
  expect(again.ok && again.changes.map((c) => c.id)).toEqual(r.changes.map((c) => c.id));
  return r.file;
}
const inFile = (file: Uint8Array): string => /<dataValidation .*<\/dataValidation>/su.exec(partsOf(file).get("/xl/worksheets/sheet1.xml") ?? "")?.[0] ?? "";
async function told(file: Uint8Array): Promise<{ readonly line: string; readonly text: string } | undefined> {
  const r = await read(file, { part: "Hires" });
  return r.ok ? r.lines.find((l) => l.part === "rules") : undefined;
}

const KINDS: readonly (readonly [CellTakes, string, string, string, string | null])[] = [
  [{ whole: { from: 1, to: 9 } }, "B2:B9", "takes a whole number between 1 and 9", 'type="whole" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="B2:B9"><formula1>1</formula1><formula2>9</formula2>', "Hires!B3"],
  [{ number: { from: 2.75 } }, "B2:B9", "takes a number at least 2.75", 'type="decimal" operator="greaterThanOrEqual" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="B2:B9"><formula1>2.75</formula1></', "Hires!B4"],
  [{ number: { to: "=$F$1" } }, "B2:B9", "takes a number at most =$F$1", 'operator="lessThanOrEqual" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="B2:B9"><formula1>$F$1</formula1></', "Hires!B3"],
  [{ date: { from: "2027-01-01", to: "2027-12-31" } }, "C2:C9", "takes a date between 2027-01-01 and 2027-12-31", 'type="date" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="C2:C9"><formula1>46388</formula1><formula2>46752</formula2>', "Hires!C3"],
  [{ time: { from: "06:00", to: "18:00" } }, "E2:E9", "takes a time between 06:00 and 18:00", 'type="time" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="E2:E9"><formula1>0.25</formula1><formula2>0.75</formula2>', null],
  [{ length: { to: 5 } }, "D2:D9", "takes a text whose length is at most 5", 'type="textLength" operator="lessThanOrEqual" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="D2:D9"><formula1>5</formula1></', "Hires!D4"],
  [{ whole: { from: 2, to: 5, not: true } }, "B2:B9", "takes a whole number not between 2 and 5", 'type="whole" operator="notBetween"', "Hires!B2"],
  [{ formula: "=COUNTIF(D$2:D$9,D2)=1" }, "D2:D9", "takes what =COUNTIF(D$2:D$9,D2)=1 allows", 'type="custom" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="D2:D9"><formula1>COUNTIF(D$2:D$9,D2)=1</formula1></', "Hires!D2"],
];

test.each(KINDS)("%j is written as Excel writes it, read in words that give the same rule, and `check` names the cells it does not take", async (takes, cells, words, xml, off) => {
  const file = await made(HIRES, { takes, of: `Hires!${cells}` });
  expect(inFile(file)).toContain(xml);
  const line = await told(file);
  expect(line?.text).toBe(`validation ${cells}: ${words}`);
  // The words alone, and the whole line on a sheet without it, ask for that very rule.
  expect(inFile(await made(HIRES, { takes: words, of: `Hires!${cells}` }))).toBe(inFile(file));
  expect(inFile(await made(HIRES, { into: "Hires", part: "rules", text: line?.text ?? "" }))).toBe(inFile(file));
  const seen = await check(file, { against: HIRES });
  expect(seen.ok && [seen.found.map((f) => [f.code, f.line]), seen.notes]).toEqual([off === null ? [] : [["off_its_rule", off]], []]);
});

test("a rule says its hint and its error, which stay as its bounds change, and goes with null", async () => {
  const said = { hint: "Hours, 1 to 9", error: 'Only "whole" hours,\nfrom 1 to 9' };
  const file = await made(HIRES, { takes: { whole: { from: 1, to: 9 } }, of: "Hires!B2:B9", ...said });
  expect(inFile(file)).toContain('error="Only &quot;whole&quot; hours,_x000a_from 1 to 9" prompt="Hours, 1 to 9"');
  const tail = ' · hint "Hours, 1 to 9" · error "Only \\"whole\\" hours,\\nfrom 1 to 9"';
  expect((await told(file))?.text).toBe(`validation B2:B9: takes a whole number between 1 and 9${tail}`);
  expect((await told(await made(file, { takes: { whole: { from: 1, to: 14 } }, of: "Hires!B2:B9" })))?.text).toBe(`validation B2:B9: takes a whole number between 1 and 14${tail}`);
  expect((await told(await made(file, { choices: ["3", "14"], of: "Hires!B2:B9", hint: null })))?.text).toBe('validation B2:B9: takes one of: 3, 14 · error "Only \\"whole\\" hours,\\nfrom 1 to 9"');
  expect(inFile(await made(file, { takes: null, of: "Hires!B2:B9" }))).toBe("");
});

test("a rule that Excel would not hold is refused with what is wrong in it", async () => {
  for (const [edit, words] of [
    [{ takes: { date: { from: "2027-13-01" } }, of: "Hires!C2" }, "is no day"],
    [{ takes: { whole: { from: 9, to: 1 } }, of: "Hires!B2" }, "is the lower one"],
    [{ takes: { formula: "=COUNTIF(" }, of: "Hires!B2" }, "is no formula"],
    [{ takes: { whole: { from: 1 } }, of: "Hires!B2", error: "x".repeat(256) }, "255 characters"],
  ] satisfies [BookEdit, string][])
    expect(await change(HIRES, [edit], { author: "Ann Teal" })).toMatchObject({ ok: false, refused: [{ edit: 0, said: expect.stringContaining(words) }] });
});
