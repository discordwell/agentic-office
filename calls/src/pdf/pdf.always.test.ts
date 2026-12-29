// What holds for a PDF at every change of the program: it is changed in the usual ways and everything else in it stays,
// the calls keep their shape, and what once harmed a person's file does not come back.
import { expect, test } from "vitest";
import { changedKeys, dictOf, openObjects, sameValue, type ObjectDoc } from "@agentic-office/service/core/pdf/objects";
import { change, compare, origin, read } from "../index.ts";
import { allSaid, changed, everything, joined, lineOf, noted, part, reading, texts, values } from "./testing/calls.ts";
import { eastAsian, inScript, lettered, pdf, stream, textField } from "./testing/pdf.ts";

const BASE = pdf(
  [
    {
      text: [
        { at: [72, 90], words: "Mooring licence", size: 20 },
        { at: [72, 130], words: "The boat is moored at the north berth until May." },
        { at: [72, 170], words: "Two keys are kept in the Berth office." },
      ],
      on: [
        { box: [72, 300, 200, 16], keys: textField("boat", "Heron") },
        { box: [72, 330, 200, 16], keys: textField("owner") },
        { box: [72, 360, 200, 60], keys: textField("remarks", "Keys at the office", "/Ff 4096") },
        { box: [400, 90, 20, 20], keys: "/Subtype /Text /Contents (Which key?) /T (Karl Wren) /NM (kw) /F 4" },
      ],
    },
    { text: [{ at: [72, 100], words: "Life jackets are worn on the slip." }], keys: "/PieceInfo << /Berths << /Private (kept) >> >>" },
    { drawn: "q 80 0 0 80 100 562 cm /Im0 Do Q", keys: "/Resources << /XObject << /Im0 {o4} >> >>" },
  ],
  {
    catalog: "/Outlines {o0} /Names << /EmbeddedFiles << /Names [(a) {o2}] >> >> /OCProperties << /OCGs [{o5}] /D << /OFF [{o5}] >> >> /Lang (en-GB)",
    objects: [
      "<< /Type /Outlines /First {o1} /Last {o1} /Count 1 >>",
      "<< /Title (The slip) /Parent {o0} /Dest [{p1} /Fit] >>",
      "<< /Type /Filespec /F (fees.txt) /EF << /F {o3} >> >>",
      stream("/Type /EmbeddedFile", "Forty pounds a month"),
      stream("/Type /XObject /Subtype /Image /Width 8 /Height 8 /ColorSpace /DeviceGray /BitsPerComponent 8 /OC {o5}", "abcdefgh".repeat(8)),
      "<< /Type /OCG /Name (Plan) >>",
    ],
  },
);

const ONE = pdf([{ text: [{ at: [72, 90], words: "A map of the slips" }] }]);
const markOf = async (file: Uint8Array, words: string): Promise<string> => part(await reading(file), "marks").find((m) => m.words?.includes(words))?.line ?? "";

async function objectsOf(file: Uint8Array): Promise<ObjectDoc> {
  const r = await openObjects(file);
  if (!r.ok) throw new Error(JSON.stringify(r));
  return r.doc;
}

test("a value, a printed line and a mark are changed, and every other object of the file is as it was", async () => {
  const r = await changed(BASE, [{ field: "boat", value: "Curlew" }, { line: await lineOf(BASE, "north"), text: "The boat is moored at the south berth until May." }, { mark: "note", page: 2, at: [300, 100], words: "All sizes?" }]);
  expect([await texts(r.file), await values(r.file), await noted(r.file)]).toEqual([
    ["# Mooring licence", "The boat is moored at the south berth until May.", "Two keys are kept in the Berth office.", "Life jackets are worn on the slip."],
    ["Curlew", null, "Keys at the office"],
    ["Which key?", "All sizes?"],
  ]);
  const [was, now] = [await objectsOf(BASE), await objectsOf(r.file)];
  const other = was.refs().flatMap((ref) => {
    const [a, b] = [was.get(ref), now.get(ref)];
    return a === null || a.t === "null" ? [] : b === null ? [[ref, "gone"]] : sameValue(a, b) ? [] : [[ref, changedKeys(dictOf(a) ?? new Map(), dictOf(b) ?? new Map()).join()]];
  });
  // Page 1 has other text, the old one is gone, page 2 one mark more, and the field its value and its look.
  expect(other).toEqual([["6 0", "Contents"], ["7 0", "gone"], ["8 0", "Annots"], ["12 0", "V,AP"]]);
});

test("a page is turned, the others are put in another order, and all that the file holds is still there", async () => {
  const r = await changed(BASE, [{ pages: [{ page: 3, turn: 90 }, 1, 2] }]);
  const [was, now] = [await reading(BASE), await reading(r.file)];
  expect([part(now, "pages").map((p) => p.turn), part(now, "words").map((l) => [l.page, l.text])]).toEqual([[90, 0, 0], part(was, "words").map((l) => [l.page + 1, l.text])]);
  const without = (r: typeof was): unknown => [part(r, "fields").map(({ line: _, page: __, places: ___, ...f }) => f), part(r, "marks").map((m) => [m.id, m.words, m.author, m.box]), r.facts.title, r.facts.language, r.facts.may];
  expect(without(now)).toEqual(without(was));
  expect(now.facts.outline).toEqual([{ title: "The slip", to: { page: 3, y: null }, under: [] }]);
  const held = everything(r.file);
  expect(["abcdefgh".repeat(8), "Forty pounds a month", "(fees.txt)", "(kept)", "(Plan)"].filter((kept) => !held.includes(kept))).toEqual([]);
});

test("a value put in an empty field comes after the bytes given, which stay as they were, and one it has already gives the same file", async () => {
  const r = await changed(BASE, [{ field: "owner", value: "Ida Quill" }]);
  expect([r.written, r.file.length > BASE.length, r.file.slice(0, BASE.length)]).toEqual(["added", true, BASE]);
  const none = await changed(BASE, [{ field: "boat", value: "Heron" }]);
  expect([none.written, none.file, none.changes]).toEqual(["as_given", BASE, []]);
});

test("what change and join say is what compare finds between the files, by the same ids", async () => {
  const theirs = await changed(BASE, [{ field: "boat", value: "Curlew" }, { line: await lineOf(BASE, "Two keys"), text: "Three keys are kept in the Berth office." }, { remove: await markOf(BASE, "Which key?") }, { pages: [1, 2, { page: 3, turn: 90 }] }]);
  const now = (await changed(BASE, [{ field: "owner", value: "Ida Quill" }, { mark: "note", page: 2, at: [300, 100], words: "All sizes?" }])).file;
  const between = async (was: Uint8Array, is: Uint8Array): Promise<unknown> => {
    const r = await compare(was, is);
    return r.ok && r.changes;
  };
  expect(theirs.changes.map((c) => [c.kind, c.part])).toEqual(expect.arrayContaining([["text", "fields"], ["text", "words"], ["removed", "marks"]]));
  expect(await between(BASE, theirs.file)).toEqual(theirs.changes.map(({ edit: _, followed: __, ...c }) => c));
  const r = await joined({ base: BASE, theirs: theirs.file, now });
  expect(r.changes.map((c) => c.id)).toEqual(theirs.changes.map((c) => c.id));
  expect([await between(now, r.file), await between(theirs.file, r.file)]).toEqual([r.changes, r.differs]);
});

test("the calls give what they gave: the names of an answer, of a line and of a change, and a refusal with its code", async () => {
  const keys = (v: object | undefined): string => Object.keys(v ?? {}).sort().join(" ");
  const r = await reading(BASE);
  const filled = await changed(BASE, [{ field: "boat", value: "Curlew" }]);
  const both = await joined({ base: BASE, theirs: filled.file, now: (await changed(BASE, [{ field: "boat", value: "Tern" }])).file });
  expect({
    read: keys(r),
    facts: keys(r.facts),
    ...Object.fromEntries((["pages", "words", "fields", "marks"] as const).map((p) => [p, keys(part(r, p)[0])])),
    change: keys(filled),
    changed: keys(filled.changes[0]),
    join: keys(both),
    clash: keys(both.clashes[0]),
  }).toEqual({
    read: "facts format lines ok",
    facts: "attached author earlier fixed language links locked may outline scripts signatures title unseen",
    pages: "box field height holds label line page part text turn width",
    words: "box boxes field line page part text",
    fields: "box choices field fixed format kind label line most multiline page part places required several shown text typed value",
    marks: "answers author box boxes colour date field hidden id kind line on page part text words",
    change: "changes file format notes ok refused written",
    changed: "box edit field held holds id kind line now page part was",
    join: "changes clashes differs file format notes ok",
    clash: "base field id line now page part stands theirs",
  });
  expect(await change(BASE, [{ field: "bota", value: "Curlew" }], { author: "" })).toEqual({ ok: false, refused: [{ edit: 0, code: "field_not_found", said: expect.any(String) }] });
  expect(await read(BASE.slice(0, 60))).toEqual({ ok: false, refused: [{ edit: null, code: "file_unreadable", said: expect.any(String) }] });
});

// What once harmed a file, by what it was.

test("a sum, a day or a number that both changed is that of one of them, printed or in a field, and never made of both", async () => {
  const lines = ["The rent is \u00a3612.40 a month.", "Open from 1 March to 3 April, by post."];
  const base = pdf([{ text: lines.map((words, i) => ({ at: [72, 90 + 40 * i] as const, words })), on: [{ box: [72, 300, 300, 80], keys: textField("remarks", "Free from 1 March. Call 0171 555 0142.", "/Ff 4096") }] }]);
  const wrote = async (rent: string, open: string, remarks: string): Promise<Uint8Array> =>
    (await changed(base, [{ line: await lineOf(base, "rent"), text: rent }, { line: await lineOf(base, "Open"), text: open }, { field: "remarks", value: remarks }])).file;
  const one = ["The rent is \u00a3634.40 a month.", "Open from 2 March to 3 April, by post.", "Free from 1 May. Call 0171 555 0199."] as const;
  const other = ["The rent is \u00a3612.90 a month.", "Open from 1 March to 4 April, by post.", "Free from 12 March. Call 0181 555 0142."] as const;
  const [theirs, now] = [await wrote(...one), await wrote(...other)];
  for (const [prefer, stands] of [["theirs", one], ["now", other]] as const) {
    const r = await joined({ base, theirs, now }, { prefer });
    expect([...(await texts(r.file)), ...(await values(r.file))]).toEqual(stands);
    expect(r.clashes.map((c) => [c.part, c.stands]).sort()).toEqual([["fields", prefer], ["words", prefer], ["words", prefer]]);
  }
});

test("nothing goes onto another paper under the same name, or comes from one", async () => {
  const other = pdf([{ text: [{ at: [72, 90], words: "Minutes of the harbour board" }, { at: [72, 130], words: "Present were seven members, and a new crane was agreed." }] }]);
  const theirs = (await changed(BASE, [{ mark: "note", page: 1, at: [400, 200], words: "Since when?" }])).file;
  const onto = await joined({ base: BASE, theirs, now: other });
  expect([onto.file, onto.notes.map((n) => n.code)]).toEqual([other, ["another_paper", "not_joined"]]);
  const from = await joined({ base: BASE, theirs: other, now: theirs });
  expect([from.file, from.notes.map((n) => n.code)]).toEqual([theirs, ["another_paper"]]);
});

test("words that were blacked out do not come back from an older copy, in a line, a mark or a page", async () => {
  const now = (await changed(BASE, [{ blackOut: "Berth office" }])).file;
  const theirs = (await changed(BASE, [{ line: await lineOf(BASE, "north"), text: "The boat is moored at the south berth until May." }, { page: 1, at: [300, 500], text: "Ask the Berth office" }, { pages: [1, 2, 3, { from: BASE, page: 1 }] }])).file;
  const r = await joined({ base: BASE, theirs, now });
  expect([(await texts(r.file)).join(" "), await noted(r.file), part(await reading(r.file), "pages").length]).toEqual([expect.stringMatching(/south berth.*kept in the(?! Berth)/u), ["Which key?"], 3]);
  expect(r.notes.filter((n) => n.code === "kept_out").map((n) => n.said.split(" of ")[0])).toEqual(["A mark on page 1", "Page 4"]);
  expect(`${allSaid(r)} ${everything(r.file)}`).not.toMatch(/berth\s*office/iu);
});

test("a highlight on words that were blacked out since stays out and is told, one that goes on beside them comes over", async () => {
  const page = pdf([{ text: [{ at: [72, 90], words: "The boat of Karl Wren is moored at the north berth." }] }]);
  const now = (await changed(page, [{ blackOut: "Karl Wren" }])).file;
  for (const [on, stays] of [["Karl Wren", true], ["boat of Karl Wren is moored at the north berth", false], ["north berth", false]] as const) {
    const r = await joined({ base: page, theirs: (await changed(page, [{ mark: "highlight", page: 1, on }])).file, now });
    expect([on, (await noted(r.file)).length, r.notes.map((n) => n.code)]).toEqual([on, stays ? 0 : 1, stays ? ["kept_out"] : []]);
    expect(`${allSaid(r)} ${everything(r.file)}`).not.toMatch(/Wren/u);
  }
});

test("the version that a file was made from is told by its bytes, or by what is different where it was written anew", async () => {
  const two = (await changed(BASE, [{ field: "boat", value: "Curlew" }])).file;
  const three = (await changed(two, [{ remove: await lineOf(BASE, "Two keys") }])).file;
  const from = { ok: true, format: "pdf", index: 1, sure: true, alike: [1] };
  expect(await origin((await changed(two, [{ mark: "note", page: 2, at: [300, 100], words: "All sizes?" }])).file, [BASE, two, three])).toEqual(from);
  expect(await origin((await changed(two, [{ pages: [2, 1, 3] }])).file, [BASE, two, three])).toEqual(from);
});

test("a page that is out here and was written on there comes back with it, and the clash is told", async () => {
  const theirs = (await changed(BASE, [{ mark: "note", page: 2, at: [400, 100], words: "Since when?" }])).file;
  const now = (await changed(BASE, [{ remove: "p2" }])).file;
  const r = await joined({ base: BASE, theirs, now });
  expect([(await texts(r.file)).at(-1), await noted(r.file)]).toEqual(["Life jackets are worn on the slip.", ["Which key?", "Since when?"]]);
  expect(r.clashes).toMatchObject([{ theirs: expect.stringContaining("Since when?"), now: null, stands: "theirs" }]);
});

test("a page that the other side turned is turned here with what was filled in since, and turned back where that is taken back", async () => {
  const turned = (await changed(BASE, [{ pages: [{ page: 1, turn: 90 }, 2, 3] }])).file;
  const now = (await changed(BASE, [{ field: "boat", value: "Curlew" }])).file;
  const pageOne = async (file: Uint8Array): Promise<unknown> => [part(await reading(file), "pages").map((p) => p.turn), ...part(await reading(file), "fields").flatMap((f) => (f.field === "boat" ? [f.box, f.value] : []))];
  const r = await joined({ base: BASE, theirs: turned, now });
  expect(await pageOne(r.file)).toEqual([[90, 0, 0], [526, 72, 16, 200], "Curlew"]);
  const back = await joined({ base: turned, theirs: BASE, now: r.file });
  expect(await pageOne(back.file)).toEqual([[0, 0, 0], [72, 300, 200, 16], "Curlew"]);
  expect(await texts(back.file)).toEqual(await texts(BASE));
});

test("a sum that the form works out follows from what both filled in, and is no clash", async () => {
  const number = "/AA << /F << /S /JavaScript /JS (AFNumber_Format\\(2, 0, 0, 0, \"\", true\\);) >> /K << /S /JavaScript /JS (AFNumber_Keystroke\\(2, 0, 0, 0, \"\", true\\);) >> >>";
  const sum = "/Ff 1 /AA << /C << /S /JavaScript /JS (AFSimple_Calculate\\(\"SUM\", new Array \\(\"dues\", \"keys\"\\)\\);) >> >>";
  const base = pdf([{ on: [["dues", number], ["keys", number], ["total", sum]].map(([name = "", more], k) => ({ box: [72, 100 + 30 * k, 100, 16] as const, keys: textField(name, "", more) })) }]);
  const [theirs, now] = [(await changed(base, [{ field: "dues", value: 120 }])).file, (await changed(base, [{ field: "keys", value: 45.5 }])).file];
  const r = await joined({ base, theirs, now });
  expect([(await values(r.file)).map(Number), r.clashes]).toEqual([[120, 45.5, 165.5], []]);
});

test("everything taken back gives the file as it was", async () => {
  const after = (await changed(BASE, [{ field: "boat", value: "Curlew" }, { line: await lineOf(BASE, "north"), text: "The boat is moored at the south berth." }, { mark: "note", page: 2, at: [400, 100], words: "Since when?" }, { pages: [{ page: 1, turn: 90 }, 2, 3] }])).file;
  const back = await joined({ base: after, theirs: BASE, now: after });
  expect(await compare(BASE, back.file)).toMatchObject({ ok: true, changes: [] });
});

// Words blacked out are nowhere in the file.

test("words go from the title, the bookmarks and the metadata of a file with a scan, which is told as not searched", async () => {
  const scan = pdf([{ drawn: "q 595 0 0 842 0 0 cm /Im0 Do Q", keys: "/Resources << /XObject << /Im0 {o0} >> >>" }, { text: [{ at: [72, 100], words: "Berths" }] }], {
    catalog: "/Outlines {o1} /Metadata {o3}",
    objects: [
      stream("/Type /XObject /Subtype /Image /Width 8 /Height 8 /ColorSpace /DeviceGray /BitsPerComponent 8", "a".repeat(64)),
      "<< /Type /Outlines /First {o2} /Last {o2} /Count 1 >>",
      "<< /Title (Absence of Karl Wren) /Parent {o1} /Dest [{p0} /Fit] >>",
      stream("/Type /Metadata /Subtype /XML", "<x><title>Absence of Karl Wren</title></x>"),
    ],
    info: "/Subject (Karl Wren)",
  });
  const r = await changed(scan, [{ blackOut: "Karl Wren" }]);
  expect([everything(r.file).includes("Wren"), r.written, (await reading(r.file)).facts.outline.map((o) => o.title)]).toEqual([false, "whole", ["\u2026"]]);
  expect(r.notes.map((n) => [n.code, n.line])).toEqual([["page_unsearched", "p1"], ["properties_out", null], ["bookmarks_out", null]]);
});

test("words that stand in the properties alone, in a field or in a mark are gone, and the answer does not say them", async () => {
  const file = pdf([{ text: [{ at: [72, 100], words: "Berths" }], on: [
    { box: [120, 88, 200, 16], keys: textField("owner", "Karl Wren") },
    { box: [120, 118, 200, 16], keys: textField("boat", "Heron") },
    { box: [400, 90, 20, 20], keys: "/Subtype /Text /Contents (Ask Karl Wren) /NM (n) /F 4" },
    { box: [400, 190, 20, 20], keys: "/Subtype /Text /Contents (Since when?) /NM (o) /T (Karl Wren) /F 4" },
  ] }]);
  const r = await changed(file, [{ blackOut: "Ann Teal" }, { blackOut: "Karl Wren" }]);
  expect([await values(r.file), await noted(r.file)]).toEqual([[null, "Heron"], ["Since when?"]]);
  expect(`${everything(r.file)} ${allSaid(r)}`).not.toMatch(/Teal|Wren/u);
});

test("a letter whose vowel is drawn by itself, beside where the page says the letter is, goes with it", async () => {
  // As word processors print Thai: the mark says the letter, each piece of it is drawn at its own place, and the vowel takes no room.
  const objects = lettered([["21", "0e14"], ["22", "0e35"], ["23", "0e01"]], [600, 0, 600]);
  const keys = "/Resources << /Font << /F9 {o1} >> >>";
  for (const x of [66, 79]) {
    const drawn = `/Span << /ActualText <feff0e140e35> >> BDC BT /F9 16 Tf 72 742 Td <21> Tj ET BT /F9 16 Tf ${x} 745 Td <22> Tj ET EMC BT /F9 16 Tf 120 742 Td <23> Tj ET`;
    const r = await changed(pdf([{ drawn, keys }], { objects }), [{ blackOut: "\u0e14\u0e35" }]);
    expect([await texts(r.file), /<2[12]> Tj/u.test(everything(r.file))]).toEqual([["\u0e01"], false]);
  }
});

test("a name with an ending stays and is told, and a typeface's table of letters does not spell what went", async () => {
  const r = await changed(inScript(["Wren keeps the keys", "It is one of the Wrens"]), [{ blackOut: "Wren" }]);
  expect([await texts(r.file), r.notes.map((n) => [n.code, n.line])]).toEqual([["keeps the keys", "It is one of the Wrens"], [["typeface_numbered", null], ["longer_words", "p1"]]]);
  const table = /beginbfchar([\s\S]*?)endbfchar/u.exec(everything(r.file))?.[1] ?? "";
  expect([...table.matchAll(/> <([\dA-F]{4})>/gu)].map((m) => String.fromCharCode(Number.parseInt(m[1] ?? "", 16))).join("")).toBe(" IWefhiknoprsty");
});

test("a number in a Japanese line goes with all of its figures", async () => {
  const line = "\u756a\u53f7\u306f20449173\u3067\u3059\u3002";
  const wide = [...line].map((c) => c.charCodeAt(0).toString(16).padStart(4, "0")).join("");
  const r = await changed(eastAsian("UniJIS-UTF16-H", wide), [{ blackOut: "20449173" }]);
  expect((await texts(r.file)).join(" ").replaceAll(" ", "")).toBe("\u756a\u53f7\u306f\u3067\u3059\u3002");
});

test("what is to stay out of a join does not come with what may come: an answer with its note, a mark with its page, a page with a mark on it", async () => {
  const never = { never: { words: ["Karl Wren"] } } as const;
  const asked = (await changed(ONE, [{ mark: "note", page: 1, at: [400, 100], words: "Who agreed to it?" }])).file;
  const answered = (await changed(asked, [{ answer: await markOf(asked, "Who"), words: "Karl Wren agreed" }], { author: "Ida Quill" })).file;
  const thread = await joined({ base: ONE, theirs: answered, now: ONE }, never);
  expect([await noted(thread.file), thread.notes.map((n) => n.code)]).toEqual([["Who agreed to it?"], ["kept_out"]]);

  const map = (await changed(ONE, [{ mark: "note", page: 1, at: [300, 300], words: "Ask Karl Wren" }])).file;
  const paged = await joined({ base: ONE, theirs: (await changed(ONE, [{ pages: [1, { from: map }] }])).file, now: ONE }, never);
  expect([part(await reading(paged.file), "pages").length, paged.notes.map((n) => n.said.split(" of ")[0])]).toEqual([1, ["Page 2"]]);

  const owes = pdf([{ text: [{ at: [72, 90], words: "Minutes of the harbour board" }] }, { text: [{ at: [72, 90], words: "Karl Wren owes 500 pounds to the club." }] }]);
  const back = await joined({ base: owes, theirs: (await changed(owes, [{ mark: "highlight", page: 2, on: "500 pounds" }])).file, now: (await changed(owes, [{ remove: "p2" }])).file }, never);
  expect([part(await reading(back.file), "pages").length, back.clashes, back.notes.map((n) => n.code)]).toEqual([1, [], ["kept_out"]]);
  for (const r of [thread, paged, back]) expect(`${allSaid(r)} ${everything(r.file)}`).not.toMatch(/Wren/u);
});

test("a long line that went black does not come back from another copy: worded otherwise, quoted in a note, or by a name in it", async () => {
  const line = "we paid Karl Wren for the storm damage last spring";
  const base = pdf([{ text: [{ at: [72, 90], words: "Report of the board", size: 18 }, { at: [72, 130], words: line }, { at: [72, 170], words: "Nothing else was found." }] }]);
  const now = (await changed(base, [{ blackOut: line }])).file;
  const notes = ["Fine so far", "for the storm damage, is that so?", "Wren says no"];
  const theirs = (await changed(base, [{ line: await lineOf(base, "storm"), text: line.replace("spring", "summer") }, ...notes.map((words, k) => ({ mark: "note" as const, page: 1, at: [400, 100 + 40 * k] as const, words }))])).file;
  const r = await joined({ base, theirs, now });
  expect([await noted(r.file), r.notes.map((n) => n.code)]).toEqual([["Fine so far"], ["kept_out", "kept_out", "kept_out"]]);
  expect(`${allSaid(r)} ${everything(r.file)}`).not.toMatch(/paid|Wren|storm/u);
});

test("a name that only a field or a note held does not come back once it went, though no page is black", async () => {
  const base = pdf([{ text: [{ at: [72, 90], words: "Mooring licence" }], on: [{ box: [72, 300, 200, 16], keys: textField("payer", "Karl Wren") }, { box: [72, 330, 200, 16], keys: textField("sum") }, { box: [400, 90, 20, 20], keys: "/Subtype /Text /Contents (Karl Wren pays) /T (Ida Quill) /NM (n) /F 4" }] }]);
  const now = (await changed(base, [{ blackOut: "Karl Wren" }])).file;
  const moved = (await changed(base, [{ line: await markOf(base, "pays"), box: [300, 200, 20, 20] }, { field: "payer", value: "Karl Wren jr" }, { field: "sum", value: "500" }])).file;
  const r = await joined({ base, theirs: moved, now }, { prefer: "theirs" });
  expect([await values(r.file), await noted(r.file), r.notes.map((n) => n.code)]).toEqual([[null, "500"], [], ["kept_out", "kept_out"]]);
  expect(`${allSaid(r)} ${everything(r.file)}`).not.toMatch(/Wren/u);
});
