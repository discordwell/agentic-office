// What a colleague did with Track Changes on, joined by somebody else: it waits under the colleague's name, once.
import { expect, test } from "vitest";
import { join, type Edit, type WordJoined } from "./index.ts";
import { changed, decided, named, NOW, texts } from "./testing/calls.ts";
import { para, partOf, run, table, word } from "./testing/word.ts";

const base = word(
  para(run("The offer for the garden.")) +
    para(run("Half is due before we begin.")) +
    para(run("The bill is due on Friday, the rest in May.")) +
    table([["Left", "Pounds"], ["A1", "300"], ["A2", "150"], ["B7", "90"]]) +
    para(run("Yours, Dana")),
);
const LORNA = { author: "Lorna Reed", now: new Date("2027-02-01T09:00:00Z"), tracked: true };
async function joined(theirs: Uint8Array, tracked: boolean): Promise<WordJoined> {
  const r = await join({ base, theirs, now: base }, { author: "Dana Finch", date: NOW, tracked });
  if (!r.ok || r.format !== "word") throw new Error(JSON.stringify(r));
  return r;
}
const authorsIn = (file: Uint8Array): string[] => [...new Set([...partOf(file).matchAll(/<w:\w+ [^>]*w:author="([^"]*)"/gu)].map((m) => m[1] ?? ""))];

test.each([
  ["a row taken out", async (): Promise<Edit[]> => [{ remove: await named(base, "| A2") }]],
  ["a row moved", async (): Promise<Edit[]> => [{ move: await named(base, "| B7"), after: await named(base, "| Left") }]],
  ["a line moved", async (): Promise<Edit[]> => [{ move: await named(base, "Half is"), after: await named(base, "Yours") }]],
  ["a column taken out", async (): Promise<Edit[]> => [{ removeColumn: await named(base, "| A2"), column: 2 }]],
  ["a column put in", async (): Promise<Edit[]> => [{ columnAfter: await named(base, "| A2"), column: 2, values: ["Paid", "yes", "no", "no"] }]],
  ["a line cut in two", async (): Promise<Edit[]> => [{ line: await named(base, "The bill"), text: "The bill is due on Friday," }, { after: await named(base, "The bill"), text: "the rest in May." }]],
  ["two words of a line", async (): Promise<Edit[]> => [{ line: await named(base, "The bill"), text: "The bill is due on Monday, the rest in June." }]],
] as const)("%s waits once and under one name, reads as in theirs, and goes when it is rejected", async (_, edits) => {
  const theirs = (await changed(base, await edits(), LORNA)).file;
  for (const tracked of [true, false]) {
    const r = await joined(theirs, tracked);
    expect(authorsIn(r.file)).toEqual(["Lorna Reed"]);
    expect(r.differs).toEqual([]);
    expect([r.clashes, r.notes]).toEqual([[], []]);
    expect(await texts(await decided(r.file, "accept"))).toEqual(await texts(await decided(theirs, "accept")));
    expect(await texts(await decided(r.file, "reject"))).toEqual(await texts(base));
  }
});

test("a line on its way elsewhere keeps the marks that tie its two places together", async () => {
  const theirs = (await changed(base, [{ move: await named(base, "Half is"), after: await named(base, "Yours") }], LORNA)).file;
  const xml = partOf((await joined(theirs, true)).file);
  for (const mark of ["moveFromRangeStart", "moveFromRangeEnd", "moveToRangeStart", "moveToRangeEnd"]) expect(xml.match(new RegExp(`<w:${mark}\\b`, "gu"))).toHaveLength(1);
});
