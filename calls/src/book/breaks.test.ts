// Rows, columns and sheets taken out though formulas read them: refused, and done as Excel does it where the edit says so.
import { expect, test } from "vitest";
import { change, compare, read, type BookChanged, type BookEdit } from "../index.ts";
import { book, type Given, type SheetGiven } from "../testing/book.ts";

const f = (text: string, v: number): Given => ({ f: text, v });
const FEES: SheetGiven = { name: "Fees", rows: [["Boat", "Fee", "Twice"], ["Gig", 40, f("B2*2", 80)], ["Punt", 15, f("B3*2", 30)], ["Skiff", 7, f("B4*2", 14)]] };
const SUMS: SheetGiven = { name: "Sums", rows: [[f("Fees!B3", 15), f("SUM(Fees!B2:B4)", 62), f("IFERROR(Fees!B3,0)", 15)]] };
const FILE = book([FEES, SUMS], '<definedName name="Punt">Fees!$B$3</definedName>');
async function out(file: Uint8Array, edit: BookEdit): Promise<BookChanged> {
  const r = await change(file, [edit], { author: "Ann Teal" });
  if (!r.ok || r.format !== "workbook") throw new Error(JSON.stringify(r));
  const again = await compare(file, r.file);
  expect(again.ok && again.changes.map((c) => c.id)).toEqual(r.changes.map((c) => c.id));
  return r;
}
async function sums(file: Uint8Array): Promise<unknown[]> {
  const r = await read(file, { part: "Sums" });
  if (!r.ok || r.format !== "workbook") throw new Error(JSON.stringify(r));
  return r.cells.map((c) => [c.formula, c.value]);
}
const REF = { error: "#REF!" };

test("what goes though formulas read it is refused with the word that means it, and done with that word, ranges shorter and #REF! for the rest", async () => {
  for (const remove of ["Fees!3:3", "Fees!B:B", "Fees"]) {
    const r = await change(FILE, [{ remove }], { author: "Ann Teal" });
    expect(r).toMatchObject({ ok: false, refused: [{ code: "would_break_references", said: expect.stringContaining("`breaks: true`") }] });
  }
  const row = await out(FILE, { remove: "Fees!3:3", breaks: true });
  expect(await sums(row.file)).toEqual([["=Fees!#REF!", REF], ["=SUM(Fees!B2:B3)", 47], ["=IFERROR(Fees!#REF!,0)", 0]]);
  expect(row.notes).toEqual([{ code: "references_broken", line: null, said: "3 formulas have #REF! where they named what went: Sums!A1 said =Fees!B3; Sums!C1 said =IFERROR(Fees!B3,0); the name Punt said Punt: Fees!$B$3 → 15." }]);
  expect(await sums((await out(FILE, { remove: "Fees!B:B", breaks: true })).file)).toMatchObject([["=Fees!#REF!", REF], ["=SUM(Fees!#REF!)", REF], [expect.any(String), 0]]);
  const sheet = await out(FILE, { remove: "Fees", breaks: true });
  expect([await sums(sheet.file), sheet.notes.map((n) => n.code)]).toEqual([[["=#REF!", REF], ["=SUM(#REF!)", REF], ["=IFERROR(#REF!,0)", 0]], ["references_broken"]]);
  // The word alone is no fault, where nothing breaks.
  expect((await out(FILE, { remove: "Fees!4:4", breaks: true })).notes).toEqual([]);
});

