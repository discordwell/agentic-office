// Two people's changes of one PDF made into one file, and one change taken back later.
import { expect, test } from "vitest";
import { compare, join, type JoinOptions, type PdfJoined } from "../index.ts";
import { changed, NOW, part, reading } from "./testing/calls.ts";
import { pdf, textField } from "./testing/pdf.ts";

const BASE = pdf([
  {
    text: [
      { at: [72, 90], words: "Mooring licence", size: 20 },
      { at: [72, 130], words: "The boat is moored at the north berth until May." },
      { at: [72, 170], words: "Two keys are kept in the Berth office." },
    ],
    on: [
      { box: [72, 300, 200, 16], keys: textField("boat") },
      { box: [72, 330, 200, 16], keys: textField("owner") },
      { box: [72, 360, 200, 60], keys: textField("remarks", "Keys at the office", "/Ff 4096") },
    ],
  },
  { text: [{ at: [72, 100], words: "Life jackets are worn on the slip." }] },
]);

async function joined(files: Parameters<typeof join>[0], more: Partial<JoinOptions> = {}): Promise<PdfJoined> {
  const r = await join(files, { author: "Ann Teal", date: NOW, ...more });
  if (!r.ok || r.format !== "pdf") throw new Error(JSON.stringify(r));
  // What it says came over, and what an open `theirs` still has to change, is what stands in the files.
  for (const [from, told] of [[files.now, r.changes], [files.theirs, r.differs]] as const) {
    const between = await compare(from, r.file);
    expect(between.ok && between.changes).toEqual(told);
  }
  return r;
}
const values = async (file: Uint8Array): Promise<unknown[]> => part(await reading(file), "fields").map((f) => f.value);
const texts = async (file: Uint8Array): Promise<string[]> => part(await reading(file), "words").map((l) => l.text);
const lineOf = async (file: Uint8Array, words: string): Promise<string> => part(await reading(file), "words").find((l) => l.text.includes(words))?.line ?? "";

test("a form that one filled in half and another in the other half has both, and one field that both filled is named", async () => {
  const theirs = (await changed(BASE, [{ field: "boat", value: "Heron" }, { field: "remarks", value: "Two keys at the office" }])).file;
  const now = (await changed(BASE, [{ field: "owner", value: "Karl Wren" }, { field: "remarks", value: "Keys at the office from May" }])).file;
  const r = await joined({ base: BASE, theirs, now });
  expect(await values(r.file)).toEqual(["Heron", "Karl Wren", "Two keys at the office from May"]);
  expect(r.clashes).toEqual([]);
  const other = (await changed(BASE, [{ field: "boat", value: "Curlew" }])).file;
  const both = await joined({ base: BASE, theirs, now: other });
  expect(both.clashes).toMatchObject([{ part: "fields", field: "boat", theirs: expect.stringContaining("Heron"), now: expect.stringContaining("Curlew"), stands: "now" }]);
  expect((await values(both.file))[0]).toBe("Curlew");
  expect((await values((await joined({ base: BASE, theirs, now: other }, { prefer: "theirs" })).file))[0]).toBe("Heron");
});

test("two people's marks both stand, also on one mark that one moved and the other worded otherwise", async () => {
  const base = (await changed(BASE, [{ page: 1, at: [300, 500], text: "Draft" }])).file;
  const line = part(await reading(base), "marks")[0]?.line ?? "";
  const theirs = (await changed(base, [{ line, box: [100, 600, 60, 20] }, { mark: "note", page: 2, at: [400, 100], words: "Since when?" }], { author: "Karl Wren" })).file;
  const now = (await changed(base, [{ line, words: "Final" }, { mark: "note", page: 2, at: [440, 100], words: "Since May." }])).file;
  const r = await joined({ base, theirs, now });
  expect(r.clashes).toEqual([]);
  expect(part(await reading(r.file), "marks").map((m) => [m.words, m.author]).sort()).toEqual([["Final", "Ann Teal"], ["Since May.", "Ann Teal"], ["Since when?", "Karl Wren"]]);
  expect(part(await reading(r.file), "marks").find((m) => m.words === "Final")?.box.slice(0, 2)).toEqual([100, 600]);
});

test("a mark that one took off and the other wrote in stays", async () => {
  const base = (await changed(BASE, [{ mark: "note", page: 1, at: [300, 500], words: "Which berth?" }])).file;
  const line = part(await reading(base), "marks")[0]?.line ?? "";
  const [gone, worded] = [(await changed(base, [{ remove: line }])).file, (await changed(base, [{ line, words: "Which one?" }])).file];
  for (const [theirs, now] of [[gone, worded], [worded, gone]] as const) {
    const r = await joined({ base, theirs, now });
    expect(part(await reading(r.file), "marks").map((m) => m.words)).toEqual(["Which one?"]);
    expect(r.clashes).toHaveLength(1);
  }
});

test("a printed line that both changed at words far apart has both, and near each other those of the side preferred", async () => {
  const line = await lineOf(BASE, "north");
  const theirs = (await changed(BASE, [{ line, text: "The boat is moored at the south berth until May." }])).file;
  const now = (await changed(BASE, [{ line, text: "The skiff is moored at the north berth until May." }])).file;
  expect((await texts((await joined({ base: BASE, theirs, now })).file))[1]).toBe("The skiff is moored at the south berth until May.");
  const east = (await changed(BASE, [{ line, text: "The boat is moored at the east berth until June." }])).file;
  const r = await joined({ base: BASE, theirs, now: east });
  expect([(await texts(r.file))[1], r.clashes.length]).toEqual(["The boat is moored at the east berth until June.", 1]);
  expect((await texts((await joined({ base: BASE, theirs, now: east }, { prefer: "theirs" })).file))[1]).toBe("The boat is moored at the south berth until May.");
});

test("a sum, a day or a number that both changed is that of one of them, printed or in a field, and never made of both", async () => {
  const lines = ["The rent is £612.40 a month.", "Open from 1 March to 3 April, by post."];
  const base = pdf([{ text: lines.map((words, i) => ({ at: [72, 90 + 40 * i] as const, words })), on: [{ box: [72, 300, 300, 80], keys: textField("remarks", "Free from 1 March. Call 0171 555 0142.", "/Ff 4096") }] }]);
  const wrote = async (rent: string, open: string, remarks: string): Promise<Uint8Array> =>
    (await changed(base, [{ line: await lineOf(base, "rent"), text: rent }, { line: await lineOf(base, "Open"), text: open }, { field: "remarks", value: remarks }])).file;
  const one = ["The rent is £634.40 a month.", "Open from 2 March to 3 April, by post.", "Free from 1 May. Call 0171 555 0199."] as const;
  const other = ["The rent is £612.90 a month.", "Open from 1 March to 4 April, by post.", "Free from 12 March. Call 0181 555 0142."] as const;
  const [theirs, now] = [await wrote(...one), await wrote(...other)];
  for (const [prefer, stands] of [["theirs", one], ["now", other]] as const) {
    const r = await joined({ base, theirs, now }, { prefer });
    expect([...(await texts(r.file)), ...(await values(r.file))]).toEqual(stands);
    expect(r.clashes.map((c) => [c.part, c.stands])).toEqual(expect.arrayContaining([["fields", prefer], ["words", prefer], ["words", prefer]]));
  }
});

test("pages that one turned, took out or brought in are so in the other's file", async () => {
  const map = pdf([{ text: [{ at: [72, 100], words: "A map of the club." }] }]);
  const theirs = (await changed(BASE, [{ pages: [{ page: 2, turn: 90 }, 1, { from: map }] }])).file;
  const now = (await changed(BASE, [{ field: "boat", value: "Heron" }])).file;
  const r = await joined({ base: BASE, theirs, now });
  const after = await reading(r.file);
  expect(part(after, "pages").map((p) => p.turn)).toEqual([90, 0, 0]);
  expect(part(after, "fields")[0]).toMatchObject({ value: "Heron", page: 2 });
  const out = (await changed(BASE, [{ remove: "p2" }])).file;
  expect(part(await reading((await joined({ base: BASE, theirs: out, now })).file), "pages")).toHaveLength(1);
});

test("one change is taken back later, with everything done since staying", async () => {
  const after = (await changed(BASE, [{ field: "boat", value: "Heron" }, { remove: await lineOf(BASE, "Two keys") }, { page: 1, at: [300, 500], text: "Seen" }])).file;
  const now = (await changed(after, [{ field: "owner", value: "Karl Wren" }])).file;
  const seen = await compare(BASE, after);
  const id = (of: string): string => (seen.ok ? (seen.changes.find((c) => c.part === of)?.id ?? "") : "");
  const words = await joined({ base: after, theirs: BASE, now }, { only: [id("words")] });
  expect(await texts(words.file)).toContain("Two keys are kept in the Berth office.");
  expect([await values(words.file), part(await reading(words.file), "marks").length]).toEqual([["Heron", "Karl Wren", "Keys at the office"], 1]);
  const mark = await joined({ base: after, theirs: BASE, now }, { only: [id("marks"), "none"] });
  expect([await values(mark.file), part(await reading(mark.file), "marks").length]).toEqual([["Heron", "Karl Wren", "Keys at the office"], 0]);
  expect(mark.notes).toMatchObject([{ code: "change_unknown", said: expect.stringContaining("none") }]);
});

test("where one side did nothing, the file of the other is given back as it is", async () => {
  const now = (await changed(BASE, [{ field: "boat", value: "Heron" }])).file;
  const r = await joined({ base: BASE, theirs: BASE, now });
  expect([r.file, r.changes, r.notes]).toEqual([now, [], []]);
});

test("words that were blacked out do not come back from an older copy", async () => {
  const line = await lineOf(BASE, "north");
  const now = (await changed(BASE, [{ blackOut: "Berth office" }])).file;
  const theirs = (await changed(BASE, [{ line, text: "The boat is moored at the south berth until May." }, { page: 1, at: [300, 500], text: "Ask the BerthOffice" }, { pages: [1, 2, { from: BASE, page: 1 }] }])).file;
  const r = await joined({ base: BASE, theirs, now }, { never: { words: ["Berth office"] } });
  expect((await texts(r.file)).join(" ")).toMatch(/south berth/u);
  expect([(await texts(r.file)).join(" ").includes("Berth office"), part(await reading(r.file), "marks"), part(await reading(r.file), "pages").length]).toEqual([false, [], 2]);
  expect(r.notes.filter((n) => n.code === "not_joined").length).toBeGreaterThan(1);
});
