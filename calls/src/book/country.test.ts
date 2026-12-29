// A workbook read and worked out as the Excel of a person's country does it: what a formula reads out of words and
// writes into them, what they type, what they see, and which day it is there.
import { expect, test } from "vitest";
import {
  change,
  read,
  type BookChanged,
  type BookEdit,
  type BookReading,
  type ChangeOptions,
  type ReadOptions,
} from "../index.ts";
import { book, DAY } from "../testing/book.ts";

const NOW = new Date("2027-04-09T23:30:00Z");
async function changed(file: Uint8Array, edits: readonly BookEdit[], more: Partial<ChangeOptions>): Promise<BookChanged> {
  const r = await change(file, edits, { author: "Ann Teal", now: NOW, ...more });
  if (!r.ok || r.format !== "workbook") throw new Error(JSON.stringify(r));
  return r;
}
async function reading(file: Uint8Array, options: ReadOptions = {}): Promise<BookReading> {
  const r = await read(file, options);
  if (!r.ok || r.format !== "workbook") throw new Error(JSON.stringify(r));
  return r;
}
const codes = async (file: Uint8Array, edits: readonly BookEdit[], more: Partial<ChangeOptions>): Promise<string[]> =>
  (await change(file, edits, { author: "Ann Teal", now: NOW, ...more })).refused.map((r) => r.code);

test("words of the country in a line are read by it, what read gave stays, and what is two things is refused", async () => {
  const file = book([{ name: "Loft", rows: [["Boat", "Day", "Fee"], ["Gig 1", { v: 46480, s: DAY }, 1.5], ["Gig 2", { v: 46481, s: DAY }, 2.5], ["Gig 3", { v: 46482, s: DAY }, 3.5]] }]);
  const row = (await reading(file)).lines.find((l) => l.line === "Loft!2:2")?.text ?? "";
  expect(row).toBe("2 | Gig 1 | 2027-04-03 | 1.5");
  const r = await changed(file, [{ line: "Loft!2:2", text: row.replace("2027-04-03", "09.04.2027") }, { after: "Loft!4:4", text: "+ | Gig 4 | 10.4.2027 | 1.234,75" }], { country: "DE" });
  expect(r.changes.filter((c) => c.part === "cells").map((c) => c.holds.map((h) => h.value))).toEqual([[{ date: "2027-04-09" }], ["Gig 4", { date: "2027-04-10" }, 1234.75]]);
  expect(await codes(file, [{ line: "Loft!2:2", text: row.replace("1.5", "3.5") }], { country: "DE" })).toEqual(["value_ambiguous"]);
});

