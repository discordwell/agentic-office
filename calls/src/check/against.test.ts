// check with an earlier file: what a change lost, broke or left as it was, each with its code and its line as `read`
// names it, and nothing where the two are the same.
import { expect, test } from "vitest";
import { change, check, read, type Found } from "../index.ts";
import { pdf, textField } from "../pdf/testing/pdf.ts";
import { book, partsOf } from "../testing/book.ts";
import { harbour } from "../testing/deck.ts";
import { over } from "../testing/over.ts";
import { para, run, table, word } from "../testing/word.ts";

async function found(file: Uint8Array, against: Uint8Array): Promise<readonly Found[]> {
  const r = await check(file, { against });
  if (!r.ok) throw new Error(r.refused[0]?.said);
  return r.found;
}
async function changed(file: Uint8Array, edits: Parameters<typeof change>[1]): Promise<Uint8Array> {
  const r = await change(file, edits, { author: "Tove Berg", now: new Date("2027-03-01T09:00:00Z"), tracked: false });
  if (!r.ok) throw new Error(r.refused[0]?.said);
  return r.file;
}
async function lineOf(file: Uint8Array, find: string): Promise<string | undefined> {
  const r = await read(file, { find });
  return r.ok ? r.lines[0]?.line : undefined;
}

test("a total that a change left as it was in a Word file stands on its row", async () => {
  const old = word(para(run("Fees of the week")) + table([["Boat", "Fee"], ["Gig", "27"], ["Yawl", "40"], ["Skiff", "12"], ["Total", "79"]]) + para(run("Paid at the gate.")));
  const now = await changed(old, [{ line: (await lineOf(old, "Gig")) ?? "", text: "| Gig | 30 |" }]);
  const all = await found(now, old);
  expect(all).toMatchObject([{ line: await lineOf(now, "Total"), said: expect.stringContaining("82") }]);
  expect(all.every((f) => /^[a-z][a-z_]*$/u.test(f.code) && f.code !== "found" && f.said.endsWith("."))).toBe(true);
});

test("a sum typed as a number, that its rows no longer come to, and an error stand on their cells", async () => {
  const old = book([{ name: "Fees", rows: [["Boat", "Fee"], ["Gig", 27], ["Yawl", 40], ["Total", 67], ["Half", { f: "B4/B2", v: 2.48 }]] }]);
  const now = over(old, { "/xl/worksheets/sheet1.xml": (xml) => xml.replace("<v>27</v>", "<v>0</v>").replace("<v>2.48</v>", "").replace('<c r="B5"', '<c r="B5" t="e"').replace("</f></c>", "</f><v>#DIV/0!</v></c>") });
  expect(partsOf(now).get("/xl/worksheets/sheet1.xml")).toContain("#DIV/0!");
  const all = await found(now, old);
  expect(all.map((f) => [f.code, f.line])).toEqual(expect.arrayContaining([["error", "Fees!B5"], ["untrue_sum", "Fees!B4"]]));
});

test("what is gone from a slide stands on the slide", async () => {
  const old = harbour();
  const now = await changed(old, [{ remove: (await lineOf(old, "Counted at the gate")) ?? "" }]);
  const r = await read(now, { slide: 3 });
  expect(await found(now, old)).toMatchObject([{ code: "gone", line: r.ok ? r.lines[0]?.line : "", said: expect.stringMatching(/^Slide 3 .*"Counted at the gate" is gone/u) }]);
});

test("an answer that a PDF's form lost stands on its field", async () => {
  const form = (boat: string): Uint8Array => pdf([{ text: [{ at: [72, 90], words: "Boat" }], on: [{ box: [172, 78, 200, 20], keys: textField("Boat", boat) }] }]);
  const r = await read(form(""), { part: "fields" });
  expect(await found(form(""), form("Heron"))).toMatchObject([{ code: "answers_emptied", line: r.ok ? r.lines[0]?.line : "" }]);
});

test("two equal files have nothing between them, and one of another format is refused", async () => {
  const file = word(para(run("The gate is shut at dusk.")));
  expect(await found(file, Uint8Array.from(file))).toEqual([]);
  const r = await check(file, { against: harbour() });
  expect(r.ok ? "" : r.refused[0]?.code).toBe("other_format");
});
