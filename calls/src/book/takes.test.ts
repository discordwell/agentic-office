// Rules for what cells take: written as Excel writes them, told by `read` in the words the edit takes.
import { expect, test } from "vitest";
import { change, compare, read, type BookEdit } from "../index.ts";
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

