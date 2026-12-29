// Two people's changes of one PDF made into one file, and one change taken back later. What is to stay out does.
import { expect, test } from "vitest";
import { compare, join } from "../index.ts";
import { lostSaid, lostWords, strayWords } from "./counted.ts";
import { allSaid, changed, everything, joined, latin1, lineOf, noted, part, reading, texts, values } from "./testing/calls.ts";
import { pdf, stream, textField } from "./testing/pdf.ts";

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

test("a form that two people filled in has what both wrote, and of a field that both filled the value of the side preferred, with a clash", async () => {
  const theirs = (await changed(BASE, [{ field: "boat", value: "Heron" }, { field: "remarks", value: "Spare keys at the office" }])).file;
  const now = (await changed(BASE, [{ field: "owner", value: "Karl Wren" }, { field: "remarks", value: "Keys at the office from May" }])).file;
  const r = await joined({ base: BASE, theirs, now });
  expect([await values(r.file), r.clashes]).toEqual([["Heron", "Karl Wren", "Spare keys at the office from May"], []]);
  const other = (await changed(BASE, [{ field: "boat", value: "Curlew" }])).file;
  const both = await joined({ base: BASE, theirs, now: other });
  expect(both.clashes).toMatchObject([{ part: "fields", field: "boat", theirs: expect.stringContaining("Heron"), now: expect.stringContaining("Curlew"), stands: "now" }]);
  expect([(await values(both.file))[0], (await values((await joined({ base: BASE, theirs, now: other }, { prefer: "theirs" })).file))[0]]).toEqual(["Curlew", "Heron"]);
});

test("a printed line that both changed has both where their words stand apart, and near each other those of the side preferred", async () => {
  const line = await lineOf(BASE, "north");
  const worded = async (text: string): Promise<Uint8Array> => (await changed(BASE, [{ line, text }])).file;
  const [south, skiff, east] = [await worded("The boat is moored at the south berth until May."), await worded("The skiff is moored at the north berth until May."), await worded("The boat is moored at the east quay until May.")];
  expect((await texts((await joined({ base: BASE, theirs: south, now: skiff })).file))[1]).toBe("The skiff is moored at the south berth until May.");
  const r = await joined({ base: BASE, theirs: south, now: east });
  expect([(await texts(r.file))[1], r.clashes.length]).toEqual(["The boat is moored at the east quay until May.", 1]);
  expect((await texts((await joined({ base: BASE, theirs: south, now: east }, { prefer: "theirs" })).file))[1]).toBe("The boat is moored at the south berth until May.");
});

test("two people's marks both stand, one mark takes a new place from one and new words from the other, and stays where only one took it off", async () => {
  const base = (await changed(BASE, [{ page: 1, at: [300, 500], text: "Draft" }])).file;
  const line = part(await reading(base), "marks")[0]?.line ?? "";
  const theirs = (await changed(base, [{ line, box: [100, 600, 60, 20] }, { mark: "note", page: 2, at: [400, 100], words: "Since when?" }], { author: "Karl Wren" })).file;
  const now = (await changed(base, [{ line, words: "Final" }, { mark: "note", page: 2, at: [440, 100], words: "Since May." }])).file;
  const r = await joined({ base, theirs, now });
  const marks = part(await reading(r.file), "marks");
  expect([r.clashes, marks.map((m) => [m.words, m.author]).sort(), marks.find((m) => m.words === "Final")?.box.slice(0, 2)]).toEqual([[], [["Final", "Ann Teal"], ["Since May.", "Ann Teal"], ["Since when?", "Karl Wren"]], [100, 600]]);
  const gone = (await changed(base, [{ remove: line }])).file;
  for (const sides of [{ theirs: gone, now }, { theirs: now, now: gone }]) {
    const one = await joined({ base, ...sides });
    expect([(await noted(one.file)).includes("Final"), one.clashes.length]).toEqual([true, 1]);
  }
});

test("pages that one put in another order, took out or brought in are so in the other's file", async () => {
  const map = pdf([{ text: [{ at: [72, 100], words: "A map of the club." }] }]);
  const theirs = (await changed(BASE, [{ pages: [2, { from: map }] }])).file;
  const now = (await changed(BASE, [{ line: await lineOf(BASE, "jackets"), text: "Life jackets are worn on the quay." }])).file;
  expect(await texts((await joined({ base: BASE, theirs, now })).file)).toEqual(["Life jackets are worn on the quay.", "A map of the club."]);
  const turned = (await changed(BASE, [{ pages: [2, 1] }])).file;
  expect((await texts((await joined({ base: BASE, theirs: turned, now })).file))[0]).toBe("Life jackets are worn on the quay.");
});

test("one change is taken back later, by the id compare gives it, with everything done since staying, and an id that names none is told", async () => {
  const after = (await changed(BASE, [{ field: "boat", value: "Heron" }, { remove: await lineOf(BASE, "Two keys") }, { page: 1, at: [300, 500], text: "Seen" }])).file;
  const now = (await changed(after, [{ field: "owner", value: "Karl Wren" }])).file;
  const seen = await compare(BASE, after);
  const id = seen.ok ? (seen.changes.find((c) => c.part === "words")?.id ?? "") : "";
  const r = await joined({ base: after, theirs: BASE, now }, { only: [id, "c00000000000"] });
  expect([(await texts(r.file)).includes("Two keys are kept in the Berth office."), await values(r.file), await noted(r.file)]).toEqual([true, ["Heron", "Karl Wren", "Keys at the office"], ["Seen"]]);
  expect(r.notes).toMatchObject([{ code: "change_unknown", said: expect.stringContaining("c00000000000") }]);
});

test("where one side did nothing, the file of the other is given back as it is", async () => {
  const now = (await changed(BASE, [{ field: "boat", value: "Heron" }])).file;
  const r = await joined({ base: BASE, theirs: BASE, now });
  expect([r.file, r.changes, r.notes]).toEqual([now, [], []]);
});

test("another title, bookmark or attached file is told as a change of the file as a whole, and a join leaves it and says so", async () => {
  const about = (title: string, bookmark: string, name: string): Uint8Array => {
    const file = pdf([{ text: [{ at: [72, 90], words: "Mooring licence" }] }], {
      catalog: "/Outlines {o0} /Names << /EmbeddedFiles << /Names [(a) {o2}] >> >>",
      objects: ["<< /Type /Outlines /First {o1} /Last {o1} /Count 1 >>", `<< /Title (${bookmark}) /Parent {o0} /Dest [{p0} /Fit] >>`, `<< /Type /Filespec /F (${name}) /EF << /F {o3} >> >>`, stream("/Type /EmbeddedFile", "Berth")],
    });
    return Uint8Array.from(latin1(file).replace("(Mooring)", `(${title})`), (c) => c.charCodeAt(0));
  };
  const [base, theirs] = [about("Mooring", "Berths", "map.pdf"), about("Harbour", "Quays", "fee.pdf")];
  const r = await compare(base, theirs);
  expect(r.ok && r.changes.map((c) => [c.part, c.line, c.was, c.now])).toEqual([
    ["file", null, "title: Mooring", "title: Harbour"],
    ["file", null, "bookmark: Berths", "bookmark: Quays"],
    ["file", null, "attached: map.pdf", "attached: fee.pdf"],
  ]);
  const j = await joined({ base, theirs, now: base });
  expect([j.file, j.notes.map((n) => n.code)]).toEqual([base, ["not_joined", "not_joined", "not_joined"]]);
});

const NEVER = { never: { words: ["Karl Wren"] } } as const;
const FEW = pdf([{ text: [{ at: [72, 90], words: "Mooring licence" }] }]);
const notes = (all: readonly string[]): { mark: "note"; page: number; at: [number, number]; words: string }[] => all.map((words, k) => ({ mark: "note", page: 1, at: [400, 100 + 40 * k], words }));

test("what was kept out is told without its words, also where a longer text has them", async () => {
  const base = (await changed(BASE, [{ field: "owner", value: "Karl Wren" }, { field: "remarks", value: "Karl Wren has the keys, and KARL  WREN\nthe boat" }])).file;
  const now = (await changed(base, [{ field: "owner", value: null }, { field: "remarks", value: "He has the keys" }])).file;
  const theirs = (await changed(base, [{ field: "owner", value: "Ida Quill" }, { field: "remarks", value: null }, { field: "boat", value: "Heron of Karl Wren" }, { mark: "highlight", page: 1, on: "Two keys", words: "KarlWren agreed" }])).file;
  const r = await joined({ base, theirs, now }, NEVER);
  expect(r.notes.map((n) => [n.code, /^(.*?)(?: of `theirs`|$)/u.exec(n.said)?.[1]])).toEqual([["kept_out", "A mark on page 1"], ["kept_out", "The value of a field on page 1"], ["other_spelling", expect.stringContaining("1 place on page 1")]]);
  expect(r.clashes.map((c) => c.base)).toEqual([expect.stringMatching(/: \u2026$/u), expect.stringMatching(/: \u2026 has the keys, and \u2026\\nthe boat$/u)]);
  expect(allSaid(r)).not.toMatch(/karl|wren/iu);
});

test("words are kept out however they are spelt or parted, also over two lines or a page's end, and another name that begins like them comes over", async () => {
  const ways = ["Karl Wr\u200den", "KARL-WREN", "Karl W r e n", "K\u00e1rl Wren", "Karl Wr-\nen"];
  const r = await joined({ base: FEW, theirs: (await changed(FEW, notes([...ways, "\ubc15\uc9c0\uc21c"]))).file, now: FEW }, { never: { words: ["Karl Wren", "\ubc15\uc9c0\uc218"] } });
  expect([await noted(r.file), r.notes.map((n) => n.code)]).toEqual([["\ubc15\uc9c0\uc21c"], [...ways.map(() => "kept_out"), "other_spelling"]]);
  const two = (await changed(FEW, [{ after: await lineOf(FEW, "Mooring"), text: "It is paid by Karl\nWren the elder, in May." }])).file;
  expect(everything((await joined({ base: FEW, theirs: two, now: FEW }, NEVER)).file)).not.toMatch(/Karl[^|]*Wren the/u);
  const paged = pdf(["Mooring licence", "The boat is that of Karl", "Wren the elder."].map((words) => ({ text: [{ at: [72, 90], words }] })));
  const more = await joined({ base: FEW, theirs: paged, now: FEW }, NEVER);
  expect([await texts(more.file), more.notes.map((n) => n.code)]).toEqual([["Mooring licence"], ["kept_out", "kept_out"]]);
});

test("a paper saved over its black copy takes nothing out that is not black, and brings what it says otherwise in the same lines", async () => {
  const lines = ["The hall was full.", "Karl Wren came to the kitchen in 2019.", "The tables come from the school.", "The ovens are cleaned on Fridays.", "Tea is at four."];
  const paper = pdf([{ text: lines.map((words, k) => ({ at: [40, 50 + 14 * k] as const, words })) }]);
  const black = (await changed(paper, [{ blackOut: "Karl Wren" }])).file;
  const same = await joined({ base: black, theirs: paper, now: black }, { prefer: "theirs" });
  expect([same.file === black, same.changes, same.clashes, same.notes.map((n) => n.code)]).toEqual([true, [], [], ["kept_out"]]);
  const line = part(await reading(paper), "words")[0];
  const theirs = (await changed(paper, [{ line: line?.line ?? "", text: line?.text.replace("Fridays", "Mondays").replace("full", "empty") ?? "" }])).file;
  const r = await joined({ base: paper, theirs, now: black });
  expect((await texts(r.file)).join(" | ")).toBe("The hall was empty. | came to the kitchen in 2019. | The tables come from the school. The ovens are cleaned on Mondays. Tea is at four.");
  expect([r.clashes, /Wren/u.test(allSaid(r) + everything(r.file))]).toEqual([[], false]);
});

test("a scan that is black in part does not come again as a page of its own", async () => {
  const scan = pdf([{ text: [{ at: [72, 90], words: "Minutes of the board" }] }, { drawn: "q 595 0 0 842 0 0 cm /Im0 Do Q", keys: "/Resources << /XObject << /Im0 {o0} >> >>" }], { objects: [stream("/Type /XObject /Subtype /Image /Width 8 /Height 8 /ColorSpace /DeviceGray /BitsPerComponent 8", "abcdefgh".repeat(8))] });
  const now = (await changed(scan, [{ blackOut: [[60, 95, 220, 120]], page: 2 }])).file;
  const theirs = (await changed(scan, [{ pages: [1, 2, { from: scan, page: 2 }] }])).file;
  const r = await joined({ base: scan, theirs, now });
  expect([part(await reading(r.file), "pages").length, r.notes.map((n) => [n.code, n.said.split(" of `")[0]])]).toEqual([2, [["kept_out", "Page 3"]]]);
});

test("a file that would hold words to keep out where no line shows them is not given back", async () => {
  const mark = (name: string): Uint8Array => pdf([{ text: [{ at: [72, 90], words: "Mooring licence" }], on: [{ box: [300, 300, 20, 20], keys: `/Subtype /Text /Contents (Since when?) /NM (${name}) /F 4` }] }]);
  expect(await join({ base: FEW, theirs: mark("Karl Wren 1"), now: FEW }, { author: "", ...NEVER })).toMatchObject({ ok: false, refused: [{ code: "not_provable", said: expect.not.stringContaining("Wren") }] });
  expect((await joined({ base: FEW, theirs: mark("a 1"), now: FEW }, NEVER)).changes).toHaveLength(1);
});

test("a word that would be lost without anybody hearing of it is counted, and the join refused with a list of such", () => {
  const put = (now: string | null, was: string | null = null): { part: "words"; was: string | null; now: string | null; held: null; holds: null } => ({ part: "words", was, now, held: null, holds: null });
  const [moored, keys] = [put("The boat is moored at the south berth.", "The boat is moored at the north berth."), put("Two keys")];
  const some = { did: [moored, keys], mine: [], made: [moored], told: [], stood: [] };
  expect([lostWords(some), lostWords({ ...some, mine: [keys] }), lostWords({ ...some, told: ["Two keys"] })]).toEqual([{ theirs: ["Two", "keys"], now: [] }, { theirs: [], now: [] }, { theirs: [], now: [] }]);
  // Nor does a word of `now` go that nobody took out, or stand in another line with neither of its neighbours.
  expect(lostWords({ ...some, did: [moored], made: [moored, put(null, "Tea for four")] })).toEqual({ theirs: [], now: ["Tea", "for", "four"] });
  expect(strayWords({ ...some, did: [put("North 14 South 27", "North 14 South")], made: [put("North 27 East 14", "North East 14")] })).toEqual(["27"]);
  expect(lostSaid({ theirs: ["Two", "keys"], now: [] }, { says: (w) => w === "keys" })).toMatchObject({ edit: null, code: "words_lost", words: ["Two"] });
});
