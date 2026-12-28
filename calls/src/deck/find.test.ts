// Edits of a deck by words, `{ find, text }`: the one place where they stand, whatever holds it, and what is said where there
// is no such place.
import { expect, test } from "vitest";
import { change, read, type ChangeOptions, type DeckChanged, type DeckEdit, type Refused } from "../index.ts";
import { harbour } from "../testing/deck.ts";
import { bullets, deck, para, run, table, title as head } from "../testing/decks.ts";

const how: ChangeOptions = { author: "Ann Lark" };
async function changed(file: Uint8Array, edits: readonly DeckEdit[]): Promise<DeckChanged> {
  const r = await change(file, edits, how);
  if (!r.ok || r.format !== "deck") throw new Error(JSON.stringify(r));
  return r;
}
async function refused(file: Uint8Array, edits: readonly DeckEdit[]): Promise<Refused["refused"]> {
  const r = await change(file, edits, how);
  if (r.ok) throw new Error(JSON.stringify(r.changes));
  return r.refused;
}
async function lines(file: Uint8Array): Promise<readonly { readonly line: string; readonly text: string }[]> {
  const r = await read(file);
  if (!r.ok) throw new Error(r.refused[0]?.said);
  return r.lines;
}
const club = deck([
  { id: 256, shapes: head("Boat club") + bullets("Fees rise by 3% for all of the boats", "The slip stays free in May", "Ask Ann in the shed") },
  { id: 257, shapes: head("What it costs") + table(4, [["Boat", "Dues"], ["Gig", "£90"], ["Skiff | small", "£40"]]) },
]);

test("words that stand once are changed there, in a point, a title, a cell and the notes, and nothing else is", async () => {
  for (const [find, text, was, now] of [
    ["£90", "£95", "£90", "£95"],
    ["stays free", "costs £5", "• The slip stays free in May", "• The slip costs £5 in May"],
    ["What it costs", "What we pay", "What it costs", "What we pay"],
    ["small", "with a mast", "Skiff \\| small", "Skiff \\| with a mast"],
  ] as const) {
    const r = await changed(club, [{ find, text }]);
    expect(r.changes.map((c) => [c.kind, c.edit, c.was?.endsWith(was), c.now?.endsWith(now)])).toEqual([["text", 0, true, true]]);
    const [before, after] = [await lines(club), await lines(r.file)];
    expect(after.filter((l, k) => l.text !== before[k]?.text)).toHaveLength(1);
  }
  const notes = await changed(harbour(), [{ find: "Thank the crew", text: "Thank the cook", part: "notes" }]);
  expect(notes.changes).toMatchObject([{ part: "notes", now: "Thank the cook." }]);
});

test("a chart's title and the names in it are changed by their words, and its figures stay", async () => {
  const file = harbour();
  const chart = async (bytes: Uint8Array): Promise<string[]> => (await lines(bytes)).map((l) => l.text).filter((t) => /^(?:title: |series "|categories: )/u.test(t));
  const was = await chart(file);
  expect(was.slice(0, 3)).toEqual(["title: Boats a quarter", expect.stringContaining("categories: "), expect.stringMatching(/^series "Boats": 12 · 30 · 44/u)]);
  const r = await changed(file, [{ find: "Boats a quarter", text: "Boats we let" }]);
  expect(r.changes).toMatchObject([{ kind: "text", edit: 0 }]);
  expect(await chart(r.file)).toEqual(["title: Boats we let", ...was.slice(1)]);
  const [first = ""] = was[1]?.slice("categories: ".length).split(" · ") ?? [];
  expect(await chart((await changed(file, [{ find: first, text: "Winter" }])).file)).toEqual([was[0], was[1]?.replace(first, "Winter"), ...was.slice(2)]);
  // All of a series' name also stands in the title: there are no more words round it, and the line itself is named.
  expect(await refused(file, [{ find: "Boats", text: "Skiffs" }])).toMatchObject([{ code: "words_in_places", said: expect.stringMatching(/"Boats a" in \S+, or name the line and give its whole text: \{ line, text \}\.$/u) }]);
});

test("the rest of the line keeps its look, and several edits of one line are one change that names them all", async () => {
  const file = deck([{ id: 256, shapes: head("Boat club") + bullets(para(run("Fees rise by ") + run("3%", 'b="1"/>') + run(" in May for boats"))) }]);
  const r = await changed(file, [{ find: "3%", text: "4%" }, { find: "in May", text: "in June" }]);
  expect(r.changes.map((c) => [c.edit, c.edits, c.now])).toEqual([[0, [0, 1], expect.stringMatching(/: Fees rise by \*\*4%\*\* in June for boats$/u)]]);
  expect(await refused(file, [{ find: "Fees rise", text: "Dues rise" }, { find: "rise by", text: "go up by" }])).toMatchObject([{ edit: 1, code: "words_named_twice" }]);
});

test("words in several places and words that stand nowhere are refused with the lines, and the longer words it names stand in one", async () => {
  const [several, nowhere, whole] = [await refused(club, [{ find: "the", text: "a" }]), await refused(club, [{ find: "The slip is free in May", text: "x" }]), await refused(club, [{ find: "Boat", text: "Punt" }])];
  expect(several).toMatchObject([{ edit: 0, code: "words_in_places", lines: [{ part: "slide" }, { text: "• Ask Ann in the shed" }] }]);
  const longer = /as "([^"]+)" in \w+/u.exec(several[0]?.said ?? "")?.[1] ?? "";
  expect((await changed(club, [{ find: longer, text: longer.replace("the", "our") }])).changes).toHaveLength(1);
  expect(nowhere).toMatchObject([{ edit: 0, code: "words_not_found", lines: [{ text: "• The slip stays free in May" }] }]);
  // Whole words: "boats" holds no "Boat".
  expect(whole[0]?.lines?.map((l) => l.text)).toEqual([expect.stringContaining("Boat club"), "| Boat | Dues |"]);
  expect(await refused(club, [{ find: "Gig", text: "Punt", part: "notes" }])).toMatchObject([{ code: "words_not_found" }]);
});

test("a slide like another one takes its words by { find, text } from the one it is like", async () => {
  const [first] = await lines(club);
  const r = await changed(club, [{ like: first?.line ?? "", after: first?.line ?? "", edits: [{ find: "3%", text: "5%" }, { find: "Boat club", text: "Next year" }] }]);
  expect((await lines(r.file)).filter((l) => /[35]%|Next year|Boat club/u.test(l.text)).map((l) => l.text.split(": ").at(-1))).toEqual(["Boat club", "• Fees rise by 3% for all of the boats", "Next year", "• Fees rise by 5% for all of the boats"]);
  expect(await refused(club, [{ like: first?.line ?? "", after: null, edits: [{ find: "Gig", text: "Punt" }] }])).toMatchObject([{ edit: 0, code: "words_not_found" }]);
});

test("a cell beside the one that changes keeps the spaces and the empty paragraph it has at its ends", async () => {
  const file = deck([{ id: 256, shapes: head("Fees") + table(4, [["Gig ", "£90"], ["", "£40"]]).replace(/<a:p><a:r><a:t><\/a:t><\/a:r><\/a:p>/u, "<a:p/><a:p><a:r><a:t>Skiff</a:t></a:r></a:p>") }]);
  const r = await changed(file, [{ find: "£90", text: "£95" }]);
  expect(r.changes.map((c) => [c.was, c.now])).toEqual([["£90", "£95"]]);
  const row = (await lines(file)).find((l) => l.text.includes("Skiff"));
  expect((await changed(file, [{ line: row?.line ?? "", text: row?.text.replace("£40", "£45") ?? "" }])).changes.map((c) => [c.was, c.now])).toEqual([["£40", "£45"]]);
});
