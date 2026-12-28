// Printed words of a PDF worded otherwise, taken out and put in, in the look of the page and with nothing else moved.
import { expect, test } from "vitest";
import { changed, latin1, part, reading, refused, said } from "./testing/calls.ts";
import { pdf } from "./testing/pdf.ts";

const FILE = pdf([
  {
    text: [
      { at: [72, 90], words: "Mooring licence", size: 20 },
      { at: [72, 130], words: "The boat is moored at the north berth." },
      { at: [72, 170], words: "Two keys are kept in the Berth office." },
      { at: [72, 210], words: "The licence ends in May." },
    ],
  },
  { text: [{ at: [72, 100], words: "Life jackets are worn on the slip." }] },
]);
const texts = async (file: Uint8Array, page = 1): Promise<string[]> => part(await reading(file), "words").filter((l) => l.page === page).map((l) => l.text);
const lineOf = async (file: Uint8Array, words: string): Promise<string> => part(await reading(file), "words").find((l) => l.text.includes(words))?.line ?? "";

test("a printed line is worded otherwise in its place, and the old words are nowhere in the file", async () => {
  const r = await changed(FILE, [{ line: await lineOf(FILE, "north"), text: "The boat is moored at the south berth." }]);
  expect(said(r.changes)).toEqual([{ kind: "text", was: "The boat is moored at the north berth.", now: "The boat is moored at the south berth.", edit: 0 }]);
  expect([r.written, latin1(r.file).includes("north")]).toEqual(["whole", false]);
});

test("a printed line goes, and a new one comes under another in the page's look", async () => {
  const r = await changed(FILE, [{ remove: await lineOf(FILE, "Two keys") }, { after: await lineOf(FILE, "ends in May"), text: "It can be renewed in April." }]);
  expect(await texts(r.file)).toEqual(["# Mooring licence", "The boat is moored at the north berth.", "The licence ends in May.", "It can be renewed in April."]);
  expect(r.changes.map((c) => [c.kind, c.edit])).toEqual([["removed", 0], ["added", 1]]);
});

test("words, marks and pages are changed in one call", async () => {
  const r = await changed(FILE, [
    { line: await lineOf(FILE, "Life"), text: "Life jackets are worn on the pier." },
    { mark: "note", page: 2, at: [400, 100], words: "Since when?" },
    { pages: [2, 1] },
  ]);
  expect(await texts(r.file, 1)).toEqual(["Life jackets are worn on the pier."]);
  expect(part(await reading(r.file), "marks")).toMatchObject([{ page: 1, words: "Since when?" }]);
  expect(new Set(r.changes.map((c) => c.edit))).toEqual(new Set([0, 1, 2]));
});

test("words that a line has no room for, and letters that no typeface has, are refused alone", async () => {
  const line = await lineOf(FILE, "ends in May");
  const long = `The licence ends in May ${"and is renewed in the Berth office each year ".repeat(4)}`;
  expect((await refused(FILE, [{ line, text: long }]))[0]).toMatchObject({ edit: 0, code: "no_room" });
  expect((await refused(FILE, [{ line, text: "The licence ends in \u4e94\u6708." }]))[0]).toMatchObject({ code: "letters_missing" });
  const r = await changed(FILE, [{ line, text: long }, { line: await lineOf(FILE, "north"), text: "The boat is moored at the south berth." }], { allOrNothing: false });
  expect([r.refused.map((x) => x.edit), r.changes.map((c) => c.edit)]).toEqual([[0], [1]]);
});
