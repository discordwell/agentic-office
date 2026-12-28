// The files held open between calls, which no answer shows.
import { expect, test } from "vitest";
import { change, compare, forget, join, read } from "./index.ts";
import { openFile } from "./open.ts";
import { pdf } from "./pdf/testing/pdf.ts";
import { book } from "./testing/books.ts";
import { changed, NOW, reading } from "./testing/calls.ts";
import { harbour } from "./testing/deck.ts";
import { ITEM, para, run, tracked, word } from "./testing/word.ts";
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

test("a file's lines are the same whoever changed it before", async () => {
  // The look of an item's number is a tracked change of one author, who alone is told it as their own.
  const look = '<w:rPr><w:sz w:val="36"/><w:rPrChange w:id="901" w:author="Ann Teal" w:date="2027-01-02T03:04:05Z"><w:rPr/></w:rPrChange></w:rPr>';
  const file = word(para(run("The gate is shut by noon.")) + para(run("The keeper pays the rent."), { props: `${ITEM}${look}` }));
  const first = await reading(file);
  forget();
  const { file: then } = await changed(file, [{ find: "shut", text: "open" }], { author: "Ann Teal", tracked: true });
  expect(await reading(file)).toEqual(first);
  const held = await reading(then);
  forget();
  expect(held).toEqual(await reading(then));
});

test("what a caller does with its bytes, or with an answer, changes no later answer", async () => {
  const file = FILE();
  const first = await reading(file);
  const again = structuredClone(first);
  (first.lines[1]?.pending as unknown as object[]).pop();
  file.fill(0);
  expect(await reading(FILE())).toEqual(again);
});

test("a version of a file held open, saved by another program, answers as one read alone", async () => {
  const clause = (k: number, words = `Clause ${k} stands as it was agreed between the two of them.`): string => para(run(words));
  const all = Array.from({ length: 900 }, (_, k) => clause(k));
  const theirs = word([...all.slice(0, 300), clause(300, "Clause 300 is theirs."), ...all.slice(301, 600), ...all.slice(601), clause(900)].join(""));
  await reading(word(all.join("")));
  const beside = await reading(theirs);
  const edit = [{ line: beside.lines[450]?.line ?? "", text: "Clause 450 is ours." }];
  const changedBeside = await changed(theirs, edit, { tracked: true });
  forget();
  expect(await reading(theirs)).toEqual(beside);
  expect(await changed(theirs, edit, { tracked: true })).toEqual(changedBeside);
});

const KINDS: [string, Uint8Array, (r: Reading) => Edit][] = [
  ["a Word file", FILE(), (r) => ({ line: r.lines[0]?.line ?? "", text: "The licence runs for two years." })],
  ["a workbook", book({ Hires: [["Boat", "Fee"], ["Gig", 27], ["Skiff", 30]] }), () => ({ cell: "Hires!B2", value: 31 })],
  ["a deck", harbour(), (r) => ({ line: r.lines.find((l) => l.text.includes("What changes"))?.line ?? "", words: "What stays" })],
  ["a PDF", pdf([{ text: [{ at: [72, 100], words: "The slip is swept weekly." }] }, {}]), () => ({ pages: [2, 1] })],
];

test.each(KINDS)("each call answers of %s as it does of one opened anew, whichever call came before it", async (_, file, edit) => {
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

test.each(KINDS)("a caller may write into the bytes it got of %s", async (_, file, edit) => {
  const by = { author: "Ann Teal", now: NOW };
  const editOf = async (bytes: Uint8Array): Promise<Edit> => {
    const r = await read(bytes);
    if (!r.ok) throw new Error(JSON.stringify(r));
    return edit(r);
  };
  /** The bytes of an answer, whose own are written over. */
  const taken = (answer: { readonly ok: boolean; readonly file?: Uint8Array }): Uint8Array => {
    if (answer.file === undefined) throw new Error(JSON.stringify(answer));
    const mine = answer.file.slice();
    answer.file.fill(0);
    return mine;
  };
  const twice = async (between: () => void): Promise<unknown[]> => {
    const made = taken(await change(file.slice(), [await editOf(file)], by));
    between();
    const back = taken(await join({ base: made, theirs: file.slice(), now: made.slice() }, { author: "Ann Teal", date: NOW }));
    between();
    return [made, back, await read(made), await read(back), taken(await change(back, [await editOf(back)], by))];
  };
  const held = await twice(() => undefined);
  expect(await twice(forget)).toEqual(held);
});

test("a large file stays held beside what it became, and a third one takes the place of the first", () => {
  const large = (first: number): Uint8Array => {
    const bytes = new Uint8Array([first]);
    openFile(bytes).weight = 120_000_000;
    return bytes;
  };
  const [given, made] = [large(1), large(2)];
  const held = openFile(given);
  openFile(made);
  expect(openFile(given)).toBe(held);
  openFile(made);
  large(3);
  expect(openFile(given)).not.toBe(held);
  forget();
});
