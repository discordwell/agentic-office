// The files held open between calls, which no answer shows.
import { expect, test } from "vitest";
import { change, compare, forget, join, read } from "./index.ts";
import { pdf } from "./pdf/testing/pdf.ts";
import { book } from "./testing/books.ts";
import { changed, NOW, reading } from "./testing/calls.ts";
import { harbour } from "./testing/deck.ts";
import { para, run, tracked, word } from "./testing/word.ts";
import type { Edit, Reading } from "./types.ts";

const FILE = (): Uint8Array =>
  word(para(run("The licence runs for a year.")) + para(run("Dues are ") + tracked("ins", 7, "paid ") + run("monthly.")));

test("a file read again, or changed from one held open, answers as one opened anew", async () => {
  const file = FILE();
  const first = await reading(file);
  const line = first.lines[0]?.line ?? "";
  const held = await changed(file, [{ line, text: "The licence runs for two years." }], { tracked: true });
  const then = await reading(held.file);
  forget();
  expect(await reading(file)).toEqual(first);
  forget();
  const anew = await changed(file, [{ line, text: "The licence runs for two years." }], { tracked: true });
  expect(anew).toEqual(held);
  forget();
  expect(await reading(anew.file)).toEqual(then);
});

test("what a caller does with its bytes, or with an answer, changes no later answer", async () => {
  const file = FILE();
  const first = await reading(file);
  const again = structuredClone(first);
  (first.lines[1]?.pending as unknown as object[]).pop();
  file.fill(0);
  expect(await reading(FILE())).toEqual(again);
});

test.each<[string, Uint8Array, (r: Reading) => Edit]>([
  ["a Word file", FILE(), (r) => ({ line: r.lines[0]?.line ?? "", text: "The licence runs for two years." })],
  ["a workbook", book({ Hires: [["Boat", "Fee"], ["Gig", 27], ["Skiff", 30]] }), () => ({ cell: "Hires!B2", value: 31 })],
  ["a deck", harbour(), (r) => ({ line: r.lines.find((l) => l.text.includes("What changes"))?.line ?? "", words: "What stays" })],
  ["a PDF", pdf([{ text: [{ at: [72, 100], words: "The slip is swept weekly." }] }, {}]), () => ({ pages: [2, 1] })],
])("each call answers of %s as it does of one opened anew, whichever call came before it", async (_, file, edit) => {
  const by = { author: "Ann Teal" };
  /** The calls in this order, `between` each two of them. */
  const answers = async (between: () => void): Promise<unknown[]> => {
    const first = await read(file);
    if (!first.ok) throw new Error(JSON.stringify(first));
    between();
    const made = await change(file, [edit(first)], { ...by, now: NOW });
    if (!made.ok) throw new Error(JSON.stringify(made));
    between();
    const apart = await compare(file, made.file);
    between();
    const both = await join({ base: file, theirs: made.file, now: file }, { ...by, date: NOW });
    between();
    const last = await read(made.file);
    expect([apart.ok, both.ok, last.ok]).toEqual([true, true, true]);
    return [first, made, apart, both, last];
  };
  const held = await answers(() => undefined);
  expect(await answers(forget)).toEqual(held);
});
