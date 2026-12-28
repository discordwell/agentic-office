// Every edit of a call names rows and columns as the file had them, also where another edit of the call puts some in.
import { expect, test } from "vitest";
import { change, read, type BookEdit } from "../index.ts";
import { book, partsOf } from "../testing/book.ts";

const FEES = book([{ name: "Fees", rows: [["Boat", "Fee"], ["Gig", 40], ["Punt", 15], ["Skiff", 7]] }]);
async function made(...edits: BookEdit[]): Promise<Uint8Array> {
  const r = await change(FEES, edits, { author: "Ann Teal" });
  if (!r.ok || r.format !== "workbook") throw new Error(JSON.stringify(r));
  expect(r.notes).toEqual([]);
  return r.file;
}
async function looks(file: Uint8Array): Promise<string[]> {
  const r = await read(file, { part: "Fees" });
  if (!r.ok || r.format !== "workbook") throw new Error(JSON.stringify(r));
  return r.lines.filter((l) => l.part === "looks").map((l) => l.text);
}
const ROW = { after: "Fees!2:2", rows: [["Dory", 9]] } satisfies BookEdit;
const look = (text: string): BookEdit => ({ into: "Fees", part: "looks", text });

test("a look goes with the cells it named past a row or a column that the call puts in, whichever edit comes first", async () => {
  expect(await looks(await made(look("A3:B3: bold"), ROW))).toEqual(["A4:B4: bold"]);
  expect(await looks(await made(ROW, look("A3:B3: bold")))).toEqual(["A4:B4: bold"]);
  expect(await looks(await made(look("B3: bold"), { into: "Fees", text: "insert 1 column after A" }))).toEqual(["C3: bold"]);
  expect(partsOf(await made(look("D3:E3: merged"), ROW)).get("/xl/worksheets/sheet1.xml")).toContain('<mergeCell ref="D4:E4"/>');
});

test("a look on the row that the call puts in at the end of the sheet is that row's", async () => {
  expect(await looks(await made({ into: "Fees", rows: [["Dory", 9]] }, look("A5:B5: bold")))).toEqual(["A5:B5: bold"]);
});
