// Printed words of a PDF worded otherwise, taken out and put in, in the look of the page and with nothing else moved.
import { expect, test } from "vitest";
import { changed, latin1, part, reading, refused, said } from "./testing/calls.ts";
import { pdf, textField } from "./testing/pdf.ts";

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

test("letters put before a word or after it go to that word", async () => {
  const file = pdf([{ text: [{ at: [72, 100], words: "The old boat is there. Fee to pay: 95.50" }] }]);
  const line = await lineOf(file, "old");
  for (const text of ["The cold boat is there. Fee to pay: 95.50", "The old boats is there. Fee to pay: 195.50", "These old boat this there. Fee to pay: 95.500"])
    expect(await texts((await changed(file, [{ line, text }])).file)).toEqual([text]);
});

test("words printed beside a form's field are changed as any others are", async () => {
  const file = pdf([{ text: [{ at: [72, 100], words: "Name of the boat:" }, { at: [72, 130], words: "Name of the owner:" }], on: [{ box: [200, 88, 200, 16], keys: textField("boat") }, { box: [200, 118, 200, 16], keys: textField("owner") }] }]);
  const r = await changed(file, [{ line: await lineOf(file, "boat"), text: "Name of the ship:" }]);
  expect(await texts(r.file)).toContain("Name of the ship:");
});

const TABLE = pdf([{
  text: ["Berth", "North", "South", "East"].flatMap((name, i) => [{ at: [80, 114 + 20 * i] as const, words: name }, { at: [230, 114 + 20 * i] as const, words: ["Fee", "120", "95", "80"][i] ?? "" }]),
  drawn: `0.5 w ${[100, 120, 140, 160, 180].map((y) => `72 ${842 - y} m 372 ${842 - y} l S`).join(" ")} ${[72, 222, 372].map((x) => `${x} 742 m ${x} 662 l S`).join(" ")}`,
}]);

test("a table goes, and one row of it", async () => {
  const [table] = part(await reading(TABLE), "words");
  expect(table?.text).toBe("Berth | Fee · North | 120 · South | 95 · East | 80");
  expect(await texts((await changed(TABLE, [{ line: table?.line ?? "", text: "Berth | Fee · North | 120 · East | 85" }])).file)).toEqual([expect.stringMatching(/^Berth \| Fee · North \| 120 ·.* East \| 85$/u)]);
  expect(await texts((await changed(TABLE, [{ remove: table?.line ?? "" }])).file)).toEqual([]);
});

test("a line with a link over it goes with the link", async () => {
  const file = pdf([{ text: [{ at: [72, 100], words: "See the map" }, { at: [72, 140], words: "Life jackets are worn." }], on: [{ box: [72, 90, 60, 14], keys: "/Subtype /Link /Border [0 0 0] /A << /S /URI /URI (https://example.org/map) >>" }] }]);
  expect((await reading(file)).facts.links).toHaveLength(1);
  const r = await changed(file, [{ remove: await lineOf(file, "map") }]);
  expect([await texts(r.file), (await reading(r.file)).facts.links]).toEqual([["Life jackets are worn."], []]);
});

test("several new lines under one stand in the order of the edits, and none of the edits is said to have done nothing", async () => {
  const after = await lineOf(FILE, "ends in May");
  const r = await changed(FILE, [{ after, text: "It is renewed in April." }, { after, text: "The fee is paid in June." }]);
  expect([(await texts(r.file)).join(" "), r.notes]).toEqual([expect.stringMatching(/ends in May\. It is renewed in April\. The fee is paid in June\.$/u), []]);
});

test("a heading's bookmark says what the heading says now, and goes with it", async () => {
  const file = pdf([{ text: [{ at: [72, 90], words: "Mooring licence", size: 20 }, { at: [72, 130], words: "The boat is moored at the north berth." }] }], {
    catalog: "/Outlines {o0}",
    objects: ["<< /Type /Outlines /First {o1} /Last {o2} /Count 2 >>", "<< /Title (Mooring licence) /Parent {o0} /Next {o2} /Dest [{p0} /Fit] >>", "<< /Title (Berths) /Parent {o0} /Prev {o1} /Dest [{p0} /Fit] >>"],
  });
  const line = await lineOf(file, "licence");
  const titles = async (f: Uint8Array): Promise<string[]> => (await reading(f)).facts.outline.map((h) => h.title);
  const worded = await changed(file, [{ line, text: "# Mooring permit" }]);
  expect([await titles(worded.file), latin1(worded.file).includes("licence")]).toEqual([["Mooring permit", "Berths"], false]);
  expect(await titles((await changed(file, [{ remove: line }])).file)).toEqual(["Berths"]);
});

test("a line that is worded otherwise and goes down for a new one over it is one change", async () => {
  const [over, under] = [await lineOf(FILE, "north"), await lineOf(FILE, "Two keys")];
  const r = await changed(FILE, [{ after: over, text: "It is paid for." }, { line: under, text: "Three keys are kept in the Berth office." }]);
  expect(r.changes.filter((c) => c.edit === 1)).toMatchObject([{ kind: "text", now: "Three keys are kept in the Berth office." }]);
});

test("words beside black do not go under it, where nobody would see them", async () => {
  const file = (await changed(pdf([{ text: [{ at: [72, 100], words: "The berth was let to Karl Wren for one year from May." }] }]), [{ blackOut: "Karl Wren" }])).file;
  const line = part(await reading(file), "words").find((l) => l.text.includes("let to"));
  expect((await refused(file, [{ line: line?.line ?? "", text: line?.text.replace("let", "formally granted") ?? "" }]))[0]).toMatchObject({ edit: 0, code: "no_room" });
});
