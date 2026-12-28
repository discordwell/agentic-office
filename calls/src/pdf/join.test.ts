// Two people's changes of one PDF made into one file, and one change taken back later.
import { expect, test } from "vitest";
import { compare, join, origin, type JoinOptions, type PdfJoined } from "../index.ts";
import { lostSaid, lostWords, strayWords } from "./counted.ts";
import { changed, latin1, NOW, part, reading } from "./testing/calls.ts";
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

async function joined(files: Parameters<typeof join>[0], more: Partial<JoinOptions> = {}): Promise<PdfJoined> {
  const r = await join(files, { author: "Ann Teal", now: NOW, ...more });
  if (!r.ok || r.format !== "pdf") throw new Error(JSON.stringify(r));
  // What it says came over, and what an open `theirs` still has to change, is what stands in the files; words that are
  // black in `now`, or that were kept out, it does not say.
  for (const [from, told] of [[files.now, r.changes], [files.theirs, r.differs]] as const) {
    const between = await compare(from, r.file);
    expect(between.ok && between.changes.map((c) => c.id)).toEqual(told.map((c) => c.id));
    if (!allSaid(r).includes("\u2026")) expect(between.ok && between.changes).toEqual(told);
  }
  return r;
}
const values = async (file: Uint8Array): Promise<unknown[]> => part(await reading(file), "fields").map((f) => f.value);
const texts = async (file: Uint8Array): Promise<string[]> => part(await reading(file), "words").map((l) => l.text);
/** All that an answer says, but for the file in it. */
const allSaid = (r: Awaited<ReturnType<typeof join>>): string => JSON.stringify(r, (key, value: unknown) => (key === "file" ? undefined : value));
const lineOf = async (file: Uint8Array, words: string): Promise<string> => part(await reading(file), "words").find((l) => l.text.includes(words))?.line ?? "";

test("a form that one filled in half and another in the other half has both, and one field that both filled is named", async () => {
  const theirs = (await changed(BASE, [{ field: "boat", value: "Heron" }, { field: "remarks", value: "Spare keys at the office" }])).file;
  const now = (await changed(BASE, [{ field: "owner", value: "Karl Wren" }, { field: "remarks", value: "Keys at the office from May" }])).file;
  const r = await joined({ base: BASE, theirs, now });
  expect(await values(r.file)).toEqual(["Heron", "Karl Wren", "Spare keys at the office from May"]);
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
  const east = (await changed(BASE, [{ line, text: "The boat is moored at the east quay until May." }])).file;
  const r = await joined({ base: BASE, theirs, now: east });
  expect([(await texts(r.file))[1], r.clashes.length]).toEqual(["The boat is moored at the east quay until May.", 1]);
  expect((await texts((await joined({ base: BASE, theirs, now: east }, { prefer: "theirs" })).file))[1]).toBe("The boat is moored at the south berth until May.");
});

test("a printed line and a field have a changed sum, and what the other side typed on at the end, though a figure stands between", async () => {
  const [was, more, typed] = ["Pay £500 within 30 days of a notice.", "Pay £560 within 30 days of a notice.", "Pay £500 within 30 days of a notice at the office."];
  const base = pdf([{ text: [{ at: [72, 90], words: was }], on: [{ box: [72, 300, 300, 80], keys: textField("remarks", was, "/Ff 4096") }] }]);
  const wrote = async (words: string): Promise<Uint8Array> => (await changed(base, [{ line: await lineOf(base, "Pay"), text: words }, { field: "remarks", value: words }])).file;
  const r = await joined({ base, theirs: await wrote(typed), now: await wrote(more) }, { prefer: "theirs" });
  const both = "Pay £560 within 30 days of a notice at the office.";
  expect([await texts(r.file), await values(r.file), r.clashes]).toEqual([[both], [both], []]);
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
  expect(r.notes.filter((n) => n.code === "kept_out").map((n) => n.said.split(" of ")[0])).toEqual(["A mark on page 1", "Page 3"]);
  expect(allSaid(r)).not.toMatch(/berth\s*office/iu);
});

test("a highlight on words that were blacked out since stays out and is told, one that goes on beside them comes over", async () => {
  const page = pdf([{ text: [{ at: [72, 90], words: "The boat of Karl Wren is moored at the north berth." }] }]);
  const now = (await changed(page, [{ blackOut: "Karl Wren" }])).file;
  for (const [on, words, stays] of [["Karl Wren", undefined, true], ["Karl Wren", "Since when?", true], ["boat of Karl Wren is moored at the north berth", undefined, false], ["north berth", "Which?", false]] as const) {
    const theirs = (await changed(page, [{ mark: "highlight", page: 1, on, ...(words === undefined ? {} : { words }) }])).file;
    for (const never of [undefined, { words: ["Karl Wren"] }]) {
      const r = await joined({ base: page, theirs, now }, never === undefined ? {} : { never });
      expect([on, part(await reading(r.file), "marks").length, r.notes.map((n) => n.code)]).toEqual([on, stays ? 0 : 1, stays ? ["kept_out"] : []]);
      expect(await everywhere(r)).not.toMatch(/Wren/u);
    }
  }
  // Where `theirs` words the line otherwise too, its words stand elsewhere: what it marks counts, and not where.
  for (const [on, stays] of [["Karl Wren", true], ["is moored", false]] as const) {
    const longer = (await changed(page, [{ line: await lineOf(page, "boat"), text: "The old wooden boat of Karl Wren is moored at the north berth." }])).file;
    const r = await joined({ base: page, theirs: (await changed(longer, [{ mark: "highlight", page: 1, on }])).file, now });
    expect([on, part(await reading(r.file), "marks").length, r.notes.map((n) => n.code).includes("kept_out")]).toEqual([on, stays ? 0 : 1, stays]);
    expect(await everywhere(r)).not.toMatch(/Wren/u);
  }
});

test("what was kept out is told without its words, also where they stood before or a longer text has them", async () => {
  const base = (await changed(BASE, [{ field: "owner", value: "Karl Wren" }, { field: "remarks", value: "Karl Wren has the keys, and KARL  WREN\nthe boat" }])).file;
  const now = (await changed(base, [{ field: "owner", value: null }, { field: "remarks", value: "He has the keys" }])).file;
  const theirs = (await changed(base, [{ field: "owner", value: "Ida Quill" }, { field: "remarks", value: null }, { field: "boat", value: "Heron of Karl Wren" }, { mark: "highlight", page: 1, on: "Two keys", words: "KarlWren agreed" }])).file;
  const r = await joined({ base, theirs, now }, { never: { words: ["Karl Wren"] } });
  expect(r.notes).toEqual([
    { code: "kept_out", line: null, said: "A mark on page 1 of `theirs` did not come over: it says words that `never` names or that are blacked out in `now`, or marks them." },
    { code: "kept_out", line: null, said: "The value of a field on page 1 of `theirs` did not come over: it says words that `never` names or that are blacked out in `now`, or marks them." },
    { code: "other_spelling", line: null, said: expect.stringContaining("1 place on page 1") },
  ]);
  expect(r.clashes.map((c) => c.base)).toEqual([expect.stringMatching(/: \u2026$/u), expect.stringMatching(/: \u2026 has the keys, and \u2026\\nthe boat$/u)]);
  expect(r.differs.map((c) => c.was)).toContainEqual(expect.stringMatching(/: Heron of \u2026$/u));
  expect(r.differs.flatMap((c) => c.held?.shown ?? [])).toContain("Heron of \u2026");
  expect(allSaid(r)).not.toMatch(/karl|wren/iu);
  // Another paper is told the same way.
  const other = await join({ base, theirs, now: pdf([{ text: [{ at: [72, 90], words: "Minutes of the harbour board" }] }]) }, { author: "", never: { words: ["Karl Wren"] } });
  expect(allSaid(other)).not.toMatch(/karl|wren/iu);
});

const NEVER = { never: { words: ["Karl Wren"] } } as const;
/** All that a file says, and what a join says of it. */
const everywhere = async (r: PdfJoined): Promise<string> => `${allSaid(r)} ${JSON.stringify(await reading(r.file))}`;

test("what is to stay out does not come with what may come: an answer with its note, a mark with its page, a page with a mark on it", async () => {
  const asked = (await changed(BASE, [{ mark: "note", page: 1, at: [400, 100], words: "Who agreed to it?" }])).file;
  const answered = (await changed(asked, [{ answer: part(await reading(asked), "marks")[0]?.line ?? "", words: "Karl Wren agreed" }], { author: "Ida Quill" })).file;
  const thread = await joined({ base: BASE, theirs: answered, now: BASE }, NEVER);
  expect([part(await reading(thread.file), "marks").map((m) => m.words), thread.notes.map((n) => n.code)]).toEqual([["Who agreed to it?"], ["kept_out"]]);

  const map = (await changed(pdf([{ text: [{ at: [72, 90], words: "A map of the slips" }] }]), [{ mark: "note", page: 1, at: [300, 300], words: "Ask Karl Wren" }])).file;
  const paged = await joined({ base: BASE, theirs: (await changed(BASE, [{ pages: [1, 2, { from: map }] }])).file, now: BASE }, NEVER);
  expect([part(await reading(paged.file), "pages").length, paged.notes.map((n) => n.said.split(" of ")[0])]).toEqual([2, ["Page 3"]]);

  const owes = pdf([{ text: [{ at: [72, 90], words: "Minutes of the harbour board" }] }, { text: [{ at: [72, 90], words: "Karl Wren owes 500 pounds to the club." }] }]);
  const back = await joined({ base: owes, theirs: (await changed(owes, [{ mark: "highlight", page: 2, on: "500 pounds" }])).file, now: (await changed(owes, [{ remove: "p2" }])).file }, NEVER);
  expect([part(await reading(back.file), "pages").length, back.clashes, back.notes.map((n) => n.code)]).toEqual([1, [], ["kept_out"]]);
  for (const r of [thread, paged, back]) expect(await everywhere(r)).not.toMatch(/Wren/u);
});

test("a long line that went black does not come back: worded otherwise, quoted, or by a name in it, and the answer does not say it", async () => {
  const line = "we paid Karl Wren for the storm damage last spring";
  const base = pdf([{ text: [{ at: [72, 90], words: "Report of the board", size: 18 }, { at: [72, 130], words: line }, { at: [72, 170], words: "Nothing else was found." }, { at: [72, 210], words: "Ida Quill" }] }]);
  const now = (await changed(base, [{ blackOut: line }, { blackOut: "Ida Quill" }])).file;
  const secret = /paid|Wren|storm|Quill/u;
  const notes = ["Fine so far", "for the storm damage, is that so?", "Wren says no", "Ask Ida Quill"];
  const theirs = (await changed(base, [{ line: await lineOf(base, "storm"), text: line.replace("spring", "summer") }, ...notes.map((words, k) => ({ mark: "note" as const, page: 1, at: [400, 100 + 40 * k] as const, words }))])).file;
  const r = await joined({ base, theirs, now });
  expect([part(await reading(r.file), "marks").map((m) => m.words), r.notes.map((n) => n.code)]).toEqual([["Fine so far"], ["kept_out", "kept_out", "kept_out", "kept_out"]]);
  expect(await everywhere(r)).not.toMatch(secret);
});

test("a paper saved over its black copy takes nothing out that is not black, and brings what it says otherwise in the same lines", async () => {
  const lines = ["The hall was full.", "Karl Wren came to the kitchen in 2019.", "The tables come from the school.", "The ovens are cleaned on Fridays.", "Tea is at four."];
  const page = (all: readonly string[]): Uint8Array => pdf([{ text: all.map((words, k) => ({ at: [40, 50 + 14 * k] as const, words })) }]);
  const paper = page(lines);
  // The black parts one printed text into three.
  const black = await changed(paper, [{ blackOut: "Karl Wren" }]);
  expect([(await texts(paper)).length, (await texts(black.file)).length]).toEqual([1, 3]);
  const [there, back] = [await compare(paper, black.file), await compare(black.file, paper)];
  expect(there.ok && back.ok && [there.changes.length, there.changes.map((c) => c.id)]).toEqual([1, back.ok && back.changes.map((c) => c.id)]);
  for (const base of [black.file, paper]) {
    const r = await joined({ base, theirs: paper, now: black.file }, { prefer: "theirs" });
    expect([r.file === black.file, r.changes, r.clashes, r.notes.map((n) => n.code)]).toEqual([true, [], [], base === paper ? [] : ["kept_out"]]);
  }
  const line = part(await reading(paper), "words")[0];
  const reworded = (await changed(paper, [{ line: line?.line ?? "", text: line?.text.replace("Fridays", "Mondays").replace("full", "empty") ?? "" }])).file;
  for (const base of [black.file, paper]) {
    const r = await joined({ base, theirs: reworded, now: black.file });
    // Beside the name nobody can tell what is of the same stretch as it, where the black came first.
    expect((await texts(r.file)).join(" | ")).toBe(`The hall was ${base === paper ? "empty" : "full"}. | came to the kitchen in 2019. | The tables come from the school. The ovens are cleaned on Mondays. Tea is at four.`);
    expect([r.clashes, r.notes.map((n) => n.said.split(" of `")[0]), /Wren/u.test(await everywhere(r))]).toEqual([[], base === paper ? [] : ["A stretch of a printed line on page 1"], false]);
  }
});

test("what is black is not taken for something `now` still says where two lines have a part of it each, or a longer word begins so", async () => {
  const base = pdf([{ text: [{ at: [72, 90], words: "Harbour Club", size: 18 }, { at: [72, 200], words: "The keys are kept by the Harbour" }, { at: [72, 400], words: "Club rules hold for all, as for other harbour clubs." }] }]);
  const now = (await changed(base, [{ blackOut: [[70, 70, 120, 26]], page: 1 }])).file;
  const r = await joined({ base: now, theirs: base, now });
  expect([r.file, r.notes.map((n) => n.code)]).toEqual([now, ["kept_out"]]);
});

test("words are kept out however they are spelt or parted, and a harmless value is not, whatever its other choices are", async () => {
  const list = "/Subtype /Widget /FT /Ch /Ff 131072 /T (payer) /Opt [(Karl Wren) (Ida Quill)] /DA (/Helv 11 Tf 0 g) /F 4";
  const base = pdf([{ text: [{ at: [72, 90], words: "Mooring licence" }], on: [{ box: [72, 100, 200, 16], keys: list }] }]);
  const ways = ["Karl Wr\u200den", "KARL-WREN", "Karl W r e n", "K\u00e1rl Wren", "Karl Wr-\nen"];
  const theirs = (await changed(base, [{ field: "payer", value: "Ida Quill" }, ...ways.map((words, k) => ({ mark: "note" as const, page: 1, at: [400, 100 + 40 * k] as const, words })), { after: await lineOf(base, "Mooring"), text: "It is paid by Karl" }, { page: 1, at: [72, 600], text: "Seen" }])).file;
  const r = await joined({ base, theirs, now: base }, NEVER);
  expect([await values(r.file), part(await reading(r.file), "marks").map((m) => m.words)]).toEqual([["Ida Quill"], ["Seen"]]);
  expect(r.notes.map((n) => n.code)).toEqual([...ways.map(() => "kept_out"), "other_spelling"]);
  // Two lines may say them only together.
  const two = (await changed(base, [{ after: await lineOf(base, "Mooring"), text: "It is paid by Karl\nWren the elder, in May." }])).file;
  const both = await joined({ base, theirs: two, now: base }, NEVER);
  expect(await everywhere(both)).not.toMatch(/Karl\b[^|]*Wren the/u);
});

test("a name that a page's end parts is kept out, on new pages and in lines worded otherwise", async () => {
  const at = (y: number, words: string): { at: [number, number]; words: string } => ({ at: [72, y], words });
  const pages = (...all: readonly (readonly { at: [number, number]; words: string }[])[]): Uint8Array => pdf(all.map((text) => ({ text })));
  const one = pages([at(90, "Minutes")]);
  const more = await joined({ base: one, theirs: pages([at(90, "Minutes")], [at(90, "The boat is that of Karl")], [at(90, "Wren the elder.")]), now: one }, NEVER);
  expect([await texts(more.file), more.notes.map((n) => n.code)]).toEqual([["Minutes"], ["kept_out", "kept_out"]]);
  const [was, is] = [["Kept by them", "now and then."], ["Kept by Karl", "Wren and then."]].map(([last = "", first = ""]) => pages([at(90, "Minutes of May"), at(780, last)], [at(90, first), at(400, "End")])) as [Uint8Array, Uint8Array];
  const worded = await joined({ base: was, theirs: is, now: was }, NEVER);
  expect([await texts(worded.file), worded.notes.map((n) => n.code)]).toEqual([await texts(was), ["kept_out", "kept_out"]]);
  // One half may be there already, and a page may have a note under its text and a head.
  const [there, half] = ["Kept by them", "Kept by Karl"].map((last) => pages([at(90, "Minutes of May"), at(780, last)], [at(90, "Wren and then."), at(400, "End")])) as [Uint8Array, Uint8Array];
  expect(await texts((await joined({ base: there, theirs: half, now: there }, NEVER)).file)).toEqual(await texts(there));
  const footed = pages([at(90, "Minutes")], [at(90, "The boat is that of Karl"), at(790, "* Under the text")], [at(30, "Of the board"), at(90, "Wren the elder.")]);
  expect(await texts((await joined({ base: one, theirs: footed, now: one }, NEVER)).file)).toEqual(["Minutes"]);
});

test("a name in another spelling is kept out and told, and one that only begins like it comes over", async () => {
  const notes = ["K\u00e1rl Wren", "karl wren", "Ask K\u00e1rl Wr\u00e9n or K\u00e1rl Wren", "\ubc15\uc9c0\uc21c", "\ubc15\uc9c0\uc218"];
  const theirs = (await changed(BASE, notes.map((words, k) => ({ mark: "note" as const, page: 1, at: [400, 100 + 40 * k] as const, words })))).file;
  const r = await joined({ base: BASE, theirs, now: BASE }, { never: { words: ["Karl Wren", "\ubc15\uc9c0\uc218"] } });
  expect(part(await reading(r.file), "marks").map((m) => m.words)).toEqual(["\ubc15\uc9c0\uc21c"]);
  expect(r.notes.map((n) => n.code)).toEqual([...Array(4).fill("kept_out"), "other_spelling"]);
  expect(r.notes.at(-1)?.said).toMatch(/3 places.* page 1 of `theirs`/u);
  expect(allSaid(r)).not.toMatch(/k[a\u00e1]rl|\ubc15\uc9c0\uc218/iu);
});

test("a scan that is black in part does not come again as a page of its own, and a word put in before the black does not hide what was under it", async () => {
  const scan = pdf([{ text: [{ at: [72, 90], words: "Minutes of the board" }] }, { drawn: "q 595 0 0 842 0 0 cm /Im0 Do Q", keys: "/Resources << /XObject << /Im0 {o0} >> >>" }], { objects: [stream("/Type /XObject /Subtype /Image /Width 8 /Height 8 /ColorSpace /DeviceGray /BitsPerComponent 8", "abcdefgh".repeat(8))] });
  const dark = (await changed(scan, [{ blackOut: [[60, 95, 220, 120]], page: 2 }])).file;
  const twice = (await changed(scan, [{ pages: [1, 2, { from: scan, page: 2 }] }])).file;
  for (const base of [scan, dark]) {
    const r = await joined({ base, theirs: twice, now: dark });
    expect([part(await reading(r.file), "pages").length, r.notes.map((n) => n.said.split(" of `")[0])]).toEqual([2, expect.arrayContaining(["Page 3"])]);
  }
  const words = "The sum was paid to Karl Wren for the crane in the month of May.";
  const paper = pdf([{ text: [{ at: [72, 90], words: "Minutes of the board", size: 18 }, { at: [72, 130], words }] }]);
  const black = (await changed(paper, [{ blackOut: "Karl Wren" }])).file;
  const theirs = (await changed(paper, [{ line: await lineOf(paper, "The sum"), text: words.replace("The sum", "The whole sum agreed") }])).file;
  const r = await joined({ base: black, theirs, now: black });
  expect([await texts(r.file), /Wren/u.test(await everywhere(r))]).toEqual([await texts(black), false]);
});

test("a name that only a field, a note or the title held does not come back once it went, though no page is black", async () => {
  const base = pdf([{ text: [{ at: [72, 90], words: "Mooring licence" }], on: [{ box: [72, 300, 200, 16], keys: textField("payer", "Karl Wren") }, { box: [72, 330, 200, 16], keys: textField("sum") }, { box: [400, 90, 20, 20], keys: "/Subtype /Text /Contents (Karl Wren pays) /T (Ida Quill) /NM (n) /F 4" }] }]);
  const note = part(await reading(base), "marks")[0]?.line ?? "";
  const now = (await changed(base, [{ blackOut: "Karl Wren" }])).file;
  const moved = (await changed(base, [{ line: note, box: [300, 200, 20, 20] }, { field: "payer", value: "Karl Wren jr" }, { field: "sum", value: "500" }, { mark: "note", page: 1, at: [400, 300], words: "By June" }], { author: "Ida Quill" })).file;
  const r = await joined({ base, theirs: moved, now }, { prefer: "theirs" });
  expect([await values(r.file), part(await reading(r.file), "marks").map((m) => m.words), r.notes.map((n) => n.code)]).toEqual([[null, "500"], ["By June"], ["kept_out", "kept_out"]]);
  expect(await everywhere(r)).not.toMatch(/Wren/u);
});

test("a file that would hold words to keep out where no line shows them is not given back", async () => {
  const page = (keys?: string): Uint8Array => pdf([{ text: [{ at: [72, 90], words: "Mooring licence" }], ...(keys === undefined ? {} : { on: [{ box: [300, 300, 20, 20] as const, keys }] }) }]);
  const mark = (name: string): Uint8Array => page(`/Subtype /Text /Contents (Since when?) /NM (${name}) /F 4`);
  expect(await join({ base: page(), theirs: mark("Karl Wren 1"), now: page() }, { author: "", ...NEVER })).toMatchObject({ ok: false, refused: [{ code: "not_provable", said: expect.not.stringContaining("Wren") }] });
  expect((await joined({ base: page(), theirs: mark("a 1"), now: page() }, NEVER)).changes).toHaveLength(1);
});

test("everything taken back gives the file as it was, and an id that names no change is told and refuses nothing", async () => {
  const after = (await changed(BASE, [{ field: "boat", value: "Heron" }, { line: await lineOf(BASE, "north"), text: "The boat is moored at the south berth." }, { mark: "note", page: 2, at: [400, 100], words: "Since when?" }, { pages: [{ page: 1, turn: 90 }, 2] }])).file;
  const back = await joined({ base: after, theirs: BASE, now: after });
  expect(await compare(BASE, back.file)).toMatchObject({ ok: true, changes: [] });
  const none = await joined({ base: after, theirs: BASE, now: after }, { only: ["c00000000000"] });
  expect([none.changes, none.notes.map((n) => n.code)]).toEqual([[], ["change_unknown"]]);
});

test("a sum that the form works out follows from what both filled in, and is no clash", async () => {
  const number = "/AA << /F << /S /JavaScript /JS (AFNumber_Format\\(2, 0, 0, 0, \"\", true\\);) >> /K << /S /JavaScript /JS (AFNumber_Keystroke\\(2, 0, 0, 0, \"\", true\\);) >> >>";
  const sum = "/Ff 1 /AA << /C << /S /JavaScript /JS (AFSimple_Calculate\\(\"SUM\", new Array \\(\"dues\", \"keys\"\\)\\);) >> >>";
  const base = pdf([{ on: [{ box: [72, 100, 100, 16], keys: textField("dues", "", number) }, { box: [72, 130, 100, 16], keys: textField("keys", "", number) }, { box: [72, 160, 100, 16], keys: textField("total", "", sum) }] }]);
  const [theirs, now] = [(await changed(base, [{ field: "dues", value: 120 }])).file, (await changed(base, [{ field: "keys", value: 45.5 }])).file];
  const r = await joined({ base, theirs, now });
  expect([(await values(r.file)).map(Number), r.clashes]).toEqual([[120, 45.5, 165.5], []]);
});

test("a page that is out here and was written on there comes back with it, and the clash is told", async () => {
  const theirs = (await changed(BASE, [{ mark: "note", page: 2, at: [400, 100], words: "Since when?" }])).file;
  const now = (await changed(BASE, [{ remove: "p2" }])).file;
  const r = await joined({ base: BASE, theirs, now });
  expect([part(await reading(r.file), "pages").length, part(await reading(r.file), "marks").map((m) => [m.page, m.words])]).toEqual([2, [[2, "Since when?"]]]);
  expect(r.clashes).toMatchObject([{ theirs: expect.stringContaining("Since when?"), now: null, stands: "theirs" }]);
});

test("what is black here does not come back from an older copy, though nobody names it", async () => {
  const now = (await changed(BASE, [{ blackOut: [[205, 160, 58, 14]], page: 1 }])).file;
  expect((await texts(now)).join(" ")).toMatch(/Two keys are kept in the/u);
  const theirs = (await changed(BASE, [{ page: 1, at: [300, 500], text: "Ask the Berth office" }, { page: 2, at: [300, 500], text: "Which jackets?" }])).file;
  const r = await joined({ base: BASE, theirs, now });
  expect(part(await reading(r.file), "marks").map((m) => m.words)).toEqual(["Which jackets?"]);
  expect(r.notes).toMatchObject([{ code: "kept_out", said: expect.stringContaining("blacked out") }]);
  expect(allSaid(r)).not.toMatch(/berth office/iu);
});

test("nothing goes onto another paper under the same name, or comes from one", async () => {
  const other = pdf([{ text: [{ at: [72, 90], words: "Minutes of the harbour board" }, { at: [72, 130], words: "Present were seven members, and a new crane was agreed." }] }]);
  const theirs = (await changed(BASE, [{ mark: "note", page: 1, at: [400, 100], words: "Since when?" }])).file;
  const onto = await joined({ base: BASE, theirs, now: other });
  expect([onto.file, onto.notes.map((n) => n.code)]).toEqual([other, ["another_paper", "not_joined"]]);
  const from = await joined({ base: BASE, theirs: other, now: theirs });
  expect([from.file, from.notes.map((n) => n.code)]).toEqual([theirs, ["another_paper"]]);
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
  expect((await joined({ base, theirs, now: theirs })).notes).toEqual([]);
});

test("the version that a file was made from is told by its bytes, or by what is different", async () => {
  const two = (await changed(BASE, [{ field: "boat", value: "Heron" }])).file;
  const three = (await changed(two, [{ field: "owner", value: "Karl Wren" }, { remove: await lineOf(BASE, "Two keys") }])).file;
  expect(await origin((await changed(two, [{ field: "remarks", value: null }])).file, [BASE, two, three])).toEqual({ ok: true, format: "pdf", index: 1, sure: true, alike: [1] });
  // Pages put in another order write the file whole.
  const anew = (await changed(two, [{ pages: [2, 1] }])).file;
  expect(await origin(anew, [BASE, two, three])).toEqual({ ok: true, format: "pdf", index: 1, sure: true, alike: [1] });
});

test("a word that would be lost without anybody hearing of it is counted, and the join refused with a list of such", () => {
  const put = (now: string | null, was: string | null = null): { part: "words"; was: string | null; now: string | null; held: null; holds: null } => ({ part: "words", was, now, held: null, holds: null });
  const [moored, keys] = [put("The boat is moored at the south berth.", "The boat is moored at the north berth."), put("Two keys")];
  const some = { did: [moored, keys], mine: [], made: [moored], told: [], stood: [] };
  expect(lostWords(some)).toEqual({ theirs: ["Two", "keys"], now: [] });
  expect([lostWords({ ...some, mine: [keys] }), lostWords({ ...some, told: ["Two keys"] })]).toEqual([{ theirs: [], now: [] }, { theirs: [], now: [] }]);
  // Nor does a word of `now` go that nobody took out.
  expect(lostWords({ ...some, did: [moored], made: [moored, put(null, "Tea for four")] })).toEqual({ theirs: [], now: ["Tea", "for", "four"] });
  // One that stands in another line has neither of its neighbours.
  const berth = put("North 14 South 27", "North 14 South");
  expect([strayWords({ ...some, did: [berth], made: [put("North 27 East 14", "North East 14")] }), strayWords({ ...some, did: [berth], made: [put("Berths: South 27", "Berths: South")] })]).toEqual([["27"], []]);
  expect(lostSaid({ theirs: ["Two", "keys"], now: [] }, { says: (w) => w === "keys" })).toMatchObject({ edit: null, code: "words_lost", said: expect.stringContaining('would not have "Two", which `theirs`'), words: ["Two"] });
});
