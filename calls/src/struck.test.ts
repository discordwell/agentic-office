// The lines that wait to go, which `read` gives with `struck`: as they were, at their places, beside the others as they are.
import { expect, test } from "vitest";
import { read, type Edit, type WordLine } from "./index.ts";
import { changed, linesOf, named } from "./testing/calls.ts";
import { commented, edited, ITEM, para, run, table, tracked, word } from "./testing/word.ts";

async function all(file: Uint8Array, more: { part?: string; find?: string } = {}): Promise<readonly WordLine[]> {
  const r = await read(file, { struck: true, ...more });
  if (!r.ok || r.format !== "word") throw new Error(JSON.stringify(r));
  return r.lines;
}
const strike = async (file: Uint8Array, ...edits: readonly Edit[]): Promise<Uint8Array> => (await changed(file, edits, { author: "Lena", tracked: true })).file;
const end = (id: number): string => `<w:rPr><w:del w:id="${id}" w:author="Lena" w:date="2027-03-02T09:00:00Z"/></w:rPr>`;

test("lines, items, rows and tables that are struck stand at their places with the text and the name they had", async () => {
  const file = word(
    ["Berths are let by the year.", "Keys are kept here."].map((t) => para(run(t), { props: ITEM })).join("") + para(run("The boats:")) + table([["Tern", "9"], ["Skiff", "4"]]) + para(run("And one more:")) + table([["Gig", "2"]]) + para(run("Yours,")),
  );
  const before = await linesOf(file);
  const after = await strike(file, ...(await Promise.all(["Berths", "Skiff", "Gig"].map(async (w) => ({ remove: await named(file, w) })))));
  const lines = await all(after);
  expect(lines.filter((l) => l.struck).map((l) => l.text)).toEqual([expect.stringContaining("Berths"), "| Skiff | 4 |", expect.stringContaining("⟦table"), "| Gig | 2 |"]);
  for (const l of lines.filter((x) => x.struck)) {
    expect(before.find((x) => x.at === l.at && x.text === l.text)?.line).toBe(l.line);
    expect(l.pending).toContainEqual(expect.objectContaining({ author: "Lena" }));
  }
  expect(lines.map((l) => l.at)).toEqual(before.map((l) => l.at));
  expect(lines.filter((l) => l.struck !== true)).toEqual(await linesOf(after));
  expect(new Set(lines.map((l) => l.line)).size).toBe(lines.length);
});

test("a line struck in part stays as it is, a comment is on the struck line that it is on, and part and find hold for it", async () => {
  const file = word(
    para(run("Keep ") + tracked("del", 1, "this"), { props: end(11) }) + para(commented(5, tracked("del", 2, "All of it goes.")), { props: end(12) }) + para(tracked("del", 3, "and ") + run("the tail.")),
    { comments: { 5: "Why?" } },
  );
  expect((await all(file)).map((l) => [l.text, l.struck, l.struck === true ? l.comments.map((c) => c.text) : null])).toEqual([["Keep ", undefined, null], ["All of it goes.", true, ["Why?"]], ["the tail.", undefined, null]]);
  expect((await all(file, { find: "all of it" })).map((l) => l.text)).toEqual(["All of it goes."]);
  expect(await all(file, { part: "header" })).toEqual([]);
  expect(await read(file, { struck: "yes" as unknown as boolean })).toMatchObject({ ok: false, refused: [{ code: "options_unread" }] });
});

test("a line that is on its way elsewhere is there at both its places, and a file with nothing struck reads as without the option", async () => {
  const file = word(["One", "Two", "Three"].map((t) => para(run(t))).join(""));
  expect(await all(file)).toEqual(await linesOf(file));
  const moved = await strike(file, { move: await named(file, "One"), after: await named(file, "Three") });
  expect((await all(moved)).map((l) => [l.text, l.struck])).toEqual([["One", true], ["Two", undefined], ["Three", undefined], ["One", undefined]]);
  const spaced = edited(moved, "/word/document.xml", (xml) => xml.replace("<w:body>", "<w:body>\n  "));
  expect((await all(spaced)).map((l) => l.text)).toEqual(["One", "Two", "Three", "One"]);
});
