// Words and what stands under a box blacked out: gone from the pages, the pictures and every copy in the file, or refused.
import { createHash } from "node:crypto";
import { deflateSync, inflateSync } from "node:zlib";
import { expect, test } from "vitest";
import type { PdfEdit } from "../index.ts";
import { changed, latin1, part, reading, refused, said } from "./testing/calls.ts";
import { BOX_LOOKS, pdf, stream, textField } from "./testing/pdf.ts";

/** All that a file holds as text, its packed streams unpacked, and the strings of its text joined. */
function all(file: Uint8Array): string {
  const text = latin1(file);
  const packed = [...text.matchAll(/stream\r?\n/gu)].flatMap((m) => {
    if (text.slice(m.index - 3, m.index) === "end") return [];
    try {
      return [latin1(inflateSync(file.subarray(m.index + m[0].length)))];
    } catch {
      return [];
    }
  });
  const whole = [text, ...packed].join("\n");
  const hex = [...whole.matchAll(/<([0-9a-f]{2,})>/giu)].map((m) => (m[1] ?? "").replace(/../gu, (h) => String.fromCharCode(Number.parseInt(h, 16)))).join("");
  return `${whole}\n${hex}`;
}
const texts = async (file: Uint8Array): Promise<string[]> => part(await reading(file), "words").map((l) => l.text);

const FILE = pdf([
  {
    text: [
      { at: [72, 90], words: "Mooring licence", size: 20 },
      { at: [72, 130], words: "The boat of Karl Wren is moored at the north berth." },
      { at: [72, 170], words: "Annual dues are paid by karl wren in May." },
    ],
  },
  { text: [{ at: [72, 100], words: "Karl" }, { at: [97, 100], words: "Wren keeps the keys with Karl" }, { at: [72, 114], words: "Wren the elder, not with Karl Wrenner." }] },
]);

test("words are blacked out wherever the pages have them, whole words in any letters and over a line's end", async () => {
  const r = await changed(FILE, [{ blackOut: "Karl Wren" }]);
  expect(said(r.changes)).toEqual([
    { kind: "blacked_out", was: "The boat of \u2026 is moored at the north berth.", now: "The boat of is moored at the north berth.", edit: 0 },
    { kind: "blacked_out", was: "Annual dues are paid by \u2026 in May.", now: "Annual dues are paid by in May.", edit: 0 },
    { kind: "blacked_out", was: expect.stringMatching(/^\u2026 keeps the keys with \u2026 the elder/u), now: expect.stringMatching(/^keeps the keys with the elder, not with Karl Wrenner\.$/u), edit: 0 },
  ]);
  expect(r.written).toBe("whole");
  expect((await texts(r.file)).join(" ")).not.toMatch(/karl wren\b/iu);
});

test("words on one page alone go there, and stay on the others", async () => {
  const r = await changed(FILE, [{ blackOut: "Karl Wren", page: 2 }]);
  expect((await texts(r.file)).join(" ")).toMatch(/The boat of Karl Wren/u);
  expect(r.changes.map((c) => [c.kind, c.page])).toEqual([["blacked_out", 2]]);
});

test("what stands under a box goes, also what nobody sees, and its copies in the properties, bookmarks and attached files", async () => {
  const file = pdf([{ text: [{ at: [72, 130], words: "The boat of Karl Wren" }], drawn: `1 1 1 rg BT /F1 11 Tf 80 ${842 - 128} Td (secret white) Tj ET 0 g BT 3 Tr /F1 11 Tf 90 ${842 - 131} Td (secret unseen) Tj ET 0 Tr` }], {
    catalog: "/Outlines {o0} /Names << /EmbeddedFiles << /Names [(a) {o2}] >> >>",
    objects: ["<< /Type /Outlines /First {o1} /Last {o1} /Count 1 >>", "<< /Title (Karl Wren) /Parent {o0} /Dest [{p0} /Fit] >>", "<< /Type /Filespec /F (copy.txt) /EF << /F {o3} >> >>", stream("/Type /EmbeddedFile", "The boat of Karl Wren"), "<< /Author (Karl Wren) >>"],
  });
  const r = await changed(file, [{ blackOut: [[70, 118, 200, 16]], page: 1 }]);
  expect(await texts(r.file)).toEqual([]);
  expect(all(r.file)).not.toMatch(/Wren|secret|copy\.txt/u);
  expect(r.notes.map((n) => n.code).sort()).toEqual(["attached_out", "bookmarks_out"]);
});

/** A grey picture of 8 by 8 pixels, each of its own light, drawn 80 points large with its corner at 100, 200. */
const PICTURE = pdf([{ drawn: `q 80 0 0 80 100 ${842 - 280} cm /Im0 Do Q`, keys: "/Resources << /XObject << /Im0 {o0} >> /Font << /F1 3 0 R >> >>" }], {
  objects: [stream("/Type /XObject /Subtype /Image /Width 8 /Height 8 /ColorSpace /DeviceGray /BitsPerComponent 8", Array.from({ length: 64 }, (_, k) => String.fromCharCode(100 + k)).join(""))],
});

test("the part of a picture under a box is painted over in the picture itself", async () => {
  const r = await changed(PICTURE, [{ blackOut: [[100, 200, 40, 40]], page: 1 }]);
  expect(r.changes).toMatchObject([{ kind: "blacked_out", part: "pages", page: 1, edit: 0 }]);
  expect(latin1(r.file)).not.toContain("defghijk");
  const at = latin1(r.file).indexOf("/Subtype /Image");
  const data = inflateSync(r.file.subarray(latin1(r.file).indexOf("stream", at) + 7));
  // Rows with what each differs in from the one over it.
  const rows: number[][] = [];
  for (let y = 0; y < 8; y++) rows.push(Array.from({ length: 8 }, (_, x) => ((data[y * 9 + 1 + x] ?? 0) + (rows[y - 1]?.[x] ?? 0)) & 0xff));
  expect(rows.map((row) => row.slice(0, 4)).slice(0, 4).flat()).toEqual(Array(16).fill(0));
  expect(rows[7]?.[7]).toBe(163);
});

test("fields and marks that say the words are emptied and taken off, and one under a box goes with what it holds", async () => {
  const file = pdf([{ text: [{ at: [72, 100], words: "Owner" }], on: [
    { box: [120, 88, 200, 16], keys: textField("owner", "Karl Wren") },
    { box: [120, 118, 200, 16], keys: textField("boat", "Heron") },
    { box: [400, 90, 20, 20], keys: "/Subtype /Text /Contents (Ask Karl Wren) /NM (n) /F 4" },
    { box: [400, 190, 20, 20], keys: "/Subtype /Text /Contents (Since when?) /NM (o) /T (Karl Wren) /F 4" },
  ] }]);
  const r = await changed(file, [{ blackOut: "Karl Wren" }]);
  const after = await reading(r.file);
  expect(part(after, "fields").map((f) => f.value)).toEqual([null, "Heron"]);
  expect(part(after, "marks").map((m) => [m.words, m.author])).toEqual([["Since when?", null]]);
  expect(all(r.file)).not.toContain("Wren");
  const under = await changed(file, [{ blackOut: [[110, 80, 250, 30]], page: 1 }]);
  expect([part(await reading(under.file), "fields").map((f) => f.field), all(under.file).includes("(Karl Wren) /DA")]).toEqual([["boat"], false]);
  expect(under.notes.map((n) => n.code)).toEqual(["words_elsewhere"]);
});

test("a drawing under a box goes, one that reaches past it is refused with a box that takes it, and rules of a table stay", async () => {
  const signature = `1 w 100 ${842 - 200} m 130 ${842 - 260} 160 ${842 - 140} 200 ${842 - 210} c S 0.5 w 60 ${842 - 205} m 400 ${842 - 205} l S`;
  const file = pdf([{ drawn: signature }]);
  const [no] = await refused(file, [{ blackOut: [[95, 190, 25, 20]], page: 1 }]);
  expect(no).toMatchObject({ edit: 0, code: "not_provable" });
  const box = JSON.parse(/\[[\d., -]+\]/u.exec(no?.said ?? "")?.[0] ?? "[]") as [number, number, number, number];
  const r = await changed(file, [{ blackOut: [box], page: 1 }]);
  const drawn = all(r.file);
  expect([/ c S/u.test(drawn), drawn.includes("400 637 l S")]).toEqual([false, true]);
});

test("a straight drawing is cut off at the box, so that no end or corner of it tells what was under it", async () => {
  const file = pdf([{ drawn: `0.2 g 100 ${842 - 300} 20 57.123 re f 0.5 w 60 ${842 - 235} m 140.25 ${842 - 235} l S` }]);
  const r = await changed(file, [{ blackOut: [[90, 230, 60, 30]], page: 1 }]);
  expect(all(r.file)).not.toMatch(/57\.123|140\.25/u);
  // The bar goes on below the box, and the line beside it.
  expect(all(r.file)).toMatch(/100 542 m 120 542 l 120 582 l 100 582 l h[\s\S]*60 607 m 90 607 l/u);
});

test("nothing in the content tells which letters went: one gap for all of them, and no text of a mark round them", async () => {
  const y = 842 - 130;
  const file = pdf([{ drawn: `BT /F1 11 Tf 72 ${y} Td (The boat of ) Tj /Span << /MCID 0 /ActualText (Karl Wren) >> BDC [(Ka) 20 (rl Wren)] TJ EMC ( is here) Tj ET /Artifact << /Contents (Karl Wren, draft) >> BDC 10 10 5 5 re f EMC % Karl Wren\n` }]);
  const content = all((await changed(file, [{ blackOut: "Karl Wren" }])).file);
  expect(content).not.toMatch(/Karl|ActualText|draft/u);
  expect(content).toMatch(/\(The boat of \) Tj\s+\/Span <<\/MCID 0>> BDC\s+\[-[\d.]+\] TJ\s+EMC \( is here\) Tj/u);
});

test("what a page no longer draws is not kept for another page that has the same list of pictures and forms", async () => {
  const form = stream("/Type /XObject /Subtype /Form /BBox [0 0 595 842] /Resources << /Font << /F1 3 0 R >> >>", `BT /F1 11 Tf 72 ${842 - 102} Td (Karl Wren) Tj ET`);
  const picture = stream("/Type /XObject /Subtype /Image /Width 8 /Height 8 /ColorSpace /DeviceGray /BitsPerComponent 8", "SECRET".padEnd(64, "x"));
  const file = pdf([{ drawn: `/Fm0 Do q 80 0 0 16 300 ${842 - 106} cm /Im0 Do Q`, keys: "/Resources {o2}" }, { text: [{ at: [72, 100], words: "Page two" }], keys: "/Resources {o2}" }], { objects: [form, picture, "<< /Font << /F1 3 0 R >> /XObject << /Fm0 {o0} /Im0 {o1} >> >>"] });
  const r = await changed(file, [{ blackOut: "Karl Wren" }, { blackOut: [[295, 85, 100, 30]], page: 1 }]);
  expect(all(r.file)).not.toMatch(/Karl|SECRET/u);
  expect(await texts(r.file)).toEqual(["Page two"]);
});

test("a stamp and a field that show the words in their drawing alone go too, and a mark that stands in the page's own list", async () => {
  const look = "BT /F1 10 Tf 2 4 Td (Seen by Karl Wren) Tj ET";
  const file = pdf([{ text: [{ at: [72, 100], words: "Karl Wren and the club" }], on: [{ box: [300, 300, 120, 16], keys: "/Subtype /Stamp /F 4", look }, { box: [300, 340, 120, 16], keys: textField("seen"), look }] }]);
  const r = await changed(file, [{ blackOut: "Karl Wren" }]);
  expect(all(r.file)).not.toMatch(/Karl/u);
  expect(part(await reading(r.file), "fields").map((f) => f.field)).toEqual(["seen"]);
  const own = pdf([{ text: [{ at: [72, 300], words: "The club" }], keys: `/Annots [<< /Type /Annot /Subtype /Link /Rect [72 ${842 - 106} 200 ${842 - 92}] /A << /S /URI /URI (https://club.example/?of=Wren) >> >>]` }]);
  expect(all((await changed(own, [{ blackOut: [[70, 90, 200, 16]], page: 1 }])).file)).not.toMatch(/club\.example/u);
});

test("words are the same with and without accents, before a footnote's figure and over a page's end", async () => {
  const file = pdf([{ text: [{ at: [72, 100], words: "Karl Wren1 keeps the keys" }, { at: [72, 780], words: "The boat is that of Karl" }] }, { text: [{ at: [72, 80], words: "Wren the elder." }] }], { catalog: "/Lang (en)", objects: [] });
  expect(await texts((await changed(file, [{ blackOut: "K\u00e1rl Wr\u00e9n" }])).file)).toEqual(["1 keeps the keys", "The boat is that of", "the elder."]);
});

/** A page whose lines are in any script, in a typeface that numbers its letters as the lines first use them. */
function inScript(lines: readonly string[]): Uint8Array {
  const letters = [...new Set(lines.flatMap((l) => [...l]))];
  const hex = (n: number, digits: number): string => n.toString(16).padStart(digits, "0");
  const code = (ch: string): string => hex(33 + letters.indexOf(ch), 2);
  const table = `begincmap 1 begincodespacerange <00> <ff> endcodespacerange\n${letters.length} beginbfchar\n${letters.map((ch) => `<${code(ch)}> <${hex(ch.charCodeAt(0), 4)}>`).join("\n")}\nendbfchar endcmap`;
  return pdf([{ drawn: lines.map((l, k) => `BT /F9 11 Tf 72 ${842 - 100 - 40 * k} Td <${[...l].map(code).join("")}> Tj ET`).join("\n"), keys: "/Resources << /Font << /F9 {o1} >> >>" }], {
    objects: [stream("", table), `<< /Type /Font /Subtype /Type1 /BaseFont /Courier /FirstChar 33 /LastChar 255 /Widths [${Array(223).fill(600).join(" ")}] /ToUnicode {o0} >>`],
  });
}

test.each([
  ["\u738b\u5c0f\u660e", "\u88ab\u544a\u738b\u5c0f\u660e\u4e8e\u4e94\u6708", ["\u88ab\u544a", "\u4e8e\u4e94\u6708"]],
  ["\uae40\ucca0\uc218", "\ud53c\uace0 \uae40\ucca0\uc218\ub294", ["\ud53c\uace0", "\ub294"]],
  ["\u0e2a\u0e21\u0e0a\u0e32\u0e22", "\u0e19\u0e32\u0e22\u0e2a\u0e21\u0e0a\u0e32\u0e22\u0e08\u0e48\u0e32\u0e22", ["\u0e19\u0e32\u0e22", "\u0e08\u0e48\u0e32\u0e22"]],
  ["\u30e4\u30de\u30c0", "\u30e4\u30de\u30c0CEO", ["CEO"]],
  ["\u30df\u30e9\u30fc", "\u30df\u30e9\u30fcCEO", ["CEO"]],
  ["\u0393\u03b9\u03ce\u03c1\u03b3\u03bf\u03c2", "\u039f \u0393\u0399\u03a9\u03a1\u0393\u039f\u03a3 \u03b5\u03b4\u03ce", ["\u039f", "\u03b5\u03b4\u03ce"]],
])("a name is found within a sentence of its script: %s", async (name, sentence, rest) => {
  const r = await changed(inScript([sentence]), [{ blackOut: name }]);
  expect((await texts(r.file)).join(" ").split(/\s+/u)).toEqual(rest);
});

// A syllable is one letter, and so is a letter with the vowels and marks at it: a name that begins like another is another.
test.each([
  ["Korean", "\ubc15\uc9c0\uc218", "\ubc15\uc9c0\uc21c"],
  ["Korean, its parts drawn one by one", "\ubc15\uc9c0\uc218", "\ubc15\uc9c0\uc21c".normalize("NFD")],
  ["Thai, a vowel over the letter", "\u0e21\u0e32\u0e19", "\u0e21\u0e32\u0e19\u0e35"],
  ["Thai, a vowel after the letter", "\u0e21\u0e32\u0e19", "\u0e21\u0e32\u0e19\u0e30"],
  ["Japanese", "\u30bf\u30ab", "\u30bf\u30ac"],
  ["Khmer, a letter under another", "\u179a\u17b8", "\u179f\u17d2\u179a\u17b8"],
  ["Latin, its accent drawn by itself", "Chloe", "Chloe\u0308lla"],
])("a name that begins like the one asked for stays, on the page and in a mark: %s", async (_, name, other) => {
  const file = (await changed(inScript([name, other]), [{ mark: "note", page: 1, at: [400, 100], words: other }])).file;
  const [r, back] = [await changed(file, [{ blackOut: name }]), await changed(file, [{ blackOut: other }])];
  const left = async (f: Uint8Array): Promise<unknown> => [await texts(f), part(await reading(f), "marks").map((m) => m.words)];
  expect([await left(r.file), await left(back.file)]).toEqual([[[other], [other]], [[name], []]]);
  expect([r, back].flatMap((x) => x.notes.map((n) => n.code)).filter((c) => c !== "typeface_numbered" && c !== "longer_words")).toEqual([]);
});

test.each([
  // Two consonants by themselves are no end of the syllable before them, nor beside a blank.
  ["\ubc15\uc9c0\uc218", "\ubc15\uc9c0\uc218\u3133", "\u3133"],
  ["\ubc15\uc9c0\uc218", "\ubc15\uc9c0\uc218 \u3160\u3160", "\u3160\u3160"],
  ["\ubc15\uc9c0\uc218", "\ubc15\uc9c0\uc218 \u3133", "\u3133"],
  // A line drawn out between the letters of an Arabic name.
  ["\u0633\u0627\u0645\u064a", "\u0633\u0627\u0640\u0640\u0645\u064a", undefined],
])("a name goes with what somebody typed after it or drew it out with: %s", async (name, typed, rest) => {
  const file = (await changed(inScript([typed]), [{ mark: "note", page: 1, at: [400, 100], words: typed }])).file;
  const r = await reading((await changed(file, [{ blackOut: name }])).file);
  expect([part(r, "words").map((l) => l.text), part(r, "marks")]).toEqual([rest === undefined ? [] : [rest], []]);
});

test("a name with other accents than it was asked for with goes too, and a note says on which page and how many, but not the name", async () => {
  const file = pdf([
    { text: [{ at: [72, 100], words: "Chlo\u00eb Wr\u00e9n and CHLOE WREN" }, { at: [72, 140], words: "Chloe Wr\u00e9n" }], on: [{ box: [120, 288, 200, 16], keys: textField("owner", "Chlo\u00eb Wren") }] },
    { text: [{ at: [72, 100], words: "Chloe Wren" }] },
  ], { catalog: "/Outlines {o0}", objects: ["<< /Type /Outlines /First {o1} /Last {o1} /Count 1 >>", "<< /Title (Chlo\u00eb Wren) /Parent {o0} /Dest [{p0} /Fit] >>"] });
  const r = await changed(file, [{ blackOut: "Chloe Wren" }]);
  expect(await texts(r.file)).toEqual(["and"]);
  const told = (all: typeof r): unknown[] => all.notes.filter((n) => n.code === "other_spelling").map((n) => [n.line, /\d+/u.exec(n.said.replace(/page \d+/u, ""))?.[0]]);
  expect(told(r)).toEqual([["p1", "3"], [null, "1"]]);
  expect(JSON.stringify([r.notes, r.changes])).not.toMatch(/chlo|wr[e\u00e9]n/iu);
  const capitals = pdf([{ text: [{ at: [72, 100], words: "KARL GROSS" }, { at: [72, 140], words: "Karl Gross" }] }]);
  expect(told(await changed(capitals, [{ blackOut: "Karl Gro\u00df" }]))).toEqual([["p1", "1"]]);
  // One place that two edits find is one, also over a page's end.
  const over = pdf([{ text: [{ at: [72, 780], words: "The boat is that of Chlo\u00eb" }] }, { text: [{ at: [72, 80], words: "Wren the elder." }] }]);
  expect(told(await changed(over, [{ blackOut: "Chloe Wren" }]))).toEqual([["p1", "1"]]);
  expect(told(await changed(file, [{ blackOut: "Chloe Wren", page: 1 }, { blackOut: "Chloe", page: 1 }]))).toEqual([["p1", "2"], [null, "1"]]);
  expect(told(await changed(over, [{ blackOut: "Chloe Wren" }, { blackOut: "Wren" }]))).toEqual([["p1", "1"]]);
  expect(told(await changed(file, [{ blackOut: "Wren", page: 1 }, { blackOut: "Chloe Wren", page: 1 }]))).toEqual([["p1", "2"], [null, "1"]]);
  // A typesetter draws the accent first and the letter under it after: that is one letter, and an apostrophe is none.
  const set = pdf([{ drawn: "BT /F1 11 Tf 72 742 Td [(Chlo) -111 (\\250) 444 (e keeps the keys)] TJ 0 -40 Td (Wren\\264s) Tj ET" }]);
  expect([told(await changed(set, [{ blackOut: "Chlo\u00eb" }])), told(await changed(set, [{ blackOut: "Chloe" }]))]).toEqual([[], [["p1", "1"]]]);
  expect((await refused(set, [{ blackOut: "Chlo" }]))[0]?.code).toBe("words_not_found");
  expect((await texts((await changed(set, [{ blackOut: "Wren" }])).file)).join(" ")).not.toContain("Wren");
  // As it was asked for, in any letters, by one edit or another.
  expect(told(await changed(file, [{ blackOut: "Chloe Wren" }, { blackOut: "Chlo\u00eb Wren" }, { blackOut: "chlo\u00eb wr\u00e9n" }, { blackOut: "Chloe Wr\u00e9n" }]))).toEqual([]);
});

/** A page with a line in a typeface that viewers have themselves, whose letters are numbered as an encoding by name has it. */
const eastAsian = (encoding: string, codes: string): Uint8Array =>
  pdf([{ drawn: `BT /F9 14 Tf 72 742 Td <${codes}> Tj ET`, keys: "/Resources << /Font << /F9 {o0} >> >>" }], {
    objects: [
      `<< /Type /Font /Subtype /Type0 /BaseFont /HeiseiMin-W3 /Encoding /${encoding} /DescendantFonts [{o1}] >>`,
      "<< /Type /Font /Subtype /CIDFontType0 /BaseFont /HeiseiMin-W3 /CIDSystemInfo << /Registry (Adobe) /Ordering (Japan1) /Supplement 2 >> /DW 1000 /W [1 16 300 17 26 500 27 95 900 231 632 500] /FontDescriptor {o2} >>",
      "<< /Type /FontDescriptor /FontName /HeiseiMin-W3 /Flags 6 /FontBBox [-123 -257 1001 910] /ItalicAngle 0 /Ascent 709 /Descent -241 /CapHeight 709 /StemV 69 >>",
    ],
  });

test("a number in a Japanese line goes with all of its figures, or not at all", async () => {
  const line = "\u756a\u53f7\u306f20449173\u3067\u3059\u3002";
  const wide = [...line].map((c) => c.charCodeAt(0).toString(16).padStart(4, "0")).join("");
  for (const encoding of ["UniJIS-UCS2-H", "UniJIS-UTF16-H"]) {
    const r = await changed(eastAsian(encoding, wide), [{ blackOut: "20449173" }]);
    expect((await texts(r.file)).join(" ").replaceAll(" ", "")).toBe("\u756a\u53f7\u306f\u3067\u3059\u3002");
  }
  // Of these letters the file has another width than is known here: one beside the number goes with it, and is told.
  const other = await changed(eastAsian("UniGB-UCS2-H", wide), [{ blackOut: "20449173" }]);
  expect([(await texts(other.file)).join("").replaceAll(" ", ""), other.notes.map((n) => [n.code, n.line, n.said.slice(0, 8)])]).toEqual(["\u756a\u53f7\u3067\u3059\u3002", [["letters_beside", "p1", "A letter"]]]);
  const [first] = [await changed(eastAsian("H", "3B334544"), [{ blackOut: "\u5c71" }])];
  expect(await texts(first.file)).toEqual(["\u7530"]);
  // One byte for a figure and two for the others: that is not read here.
  const [no] = await refused(eastAsian("90ms-RKSJ-H", "94d48d8682cd3230343439313782c582b78142"), [{ blackOut: "2044917" }]);
  expect(no).toMatchObject({ code: "not_provable", said: expect.stringContaining("typeface that is not read") });
  // A table of the file's own may have it so too. What stands on the other side of the page is none of it.
  const own = "begincmap 2 begincodespacerange <00> <80> <8140> <ffff> endcodespacerange endcmap";
  const drawn = (x: number): string => `BT /F9 14 Tf ${x} 742 Td <8e523230343439313793638142> Tj ET BT /F1 11 Tf 72 742 Td (Paid by Karl Wren) Tj ET`;
  const table = (x: number, encoding: string): Uint8Array => pdf([{ drawn: drawn(x), keys: "/Resources << /Font << /F1 3 0 R /F9 {o0} >> >>" }], {
    objects: [`<< /Type /Font /Subtype /Type0 /BaseFont /HeiseiMin-W3 /Encoding ${encoding} /DescendantFonts [{o1}] >>`, "<< /Type /Font /Subtype /CIDFontType0 /BaseFont /HeiseiMin-W3 /CIDSystemInfo << /Registry (Adobe) /Ordering (Japan1) /Supplement 2 >> /DW 1000 /FontDescriptor {o2} >>", "<< /Type /FontDescriptor /FontName /HeiseiMin-W3 /Flags 6 /FontBBox [-123 -257 1001 910] /ItalicAngle 0 /Ascent 709 /Descent -241 /CapHeight 709 /StemV 69 >>", stream("/Type /CMap /CMapName /Own", own)],
  });
  for (const encoding of ["{o3}", "/90ms-RKSJ-H"]) {
    expect((await texts((await changed(table(300, encoding), [{ blackOut: "Karl Wren" }])).file)).join(" ")).toContain("Paid by");
    expect((await refused(table(100, encoding), [{ blackOut: "Karl Wren" }]))[0]?.code).toBe("not_provable");
  }
});

test("words go where a line's end has a hyphen, and a name with a letter that is written as two", async () => {
  const file = pdf([{ text: [{ at: [72, 100], words: "Mary-Ann sails here with the co-" }, { at: [72, 114], words: "Mary-Ann owns it" }] }]);
  expect((await texts((await changed(file, [{ blackOut: "Mary-Ann" }])).file)).join(" ")).toMatch(/sails here with the co.*owns it/u);
  // \u{20bb7} is two units of UTF-16, which a reader gives one after the other.
  const name = "\u{20bb7}\u7530";
  const table = "begincmap 1 begincodespacerange <00> <ff> endcodespacerange\n3 beginbfchar\n<21> <62c5>\n<22> <d842dfb7>\n<23> <7530>\nendbfchar endcmap";
  const rare = pdf([{ drawn: "BT /F9 11 Tf 72 742 Td <21222321> Tj ET", keys: "/Resources << /Font << /F9 {o1} >> >>" }], {
    objects: [stream("", table), "<< /Type /Font /Subtype /Type1 /BaseFont /Courier /FirstChar 33 /LastChar 35 /Widths [600 600 600] /ToUnicode {o0} >>"],
  });
  expect((await texts((await changed(rare, [{ blackOut: name }])).file)).join("").replaceAll(" ", "")).toBe("\u62c5\u62c5");
});

test("a letter whose vowel is drawn by itself, beside where the page says the letter is, goes with it", async () => {
  // As word processors print Thai: the mark says the letter, each piece of it is drawn at its own place, and the vowel takes no room.
  const table = "begincmap 1 begincodespacerange <00> <ff> endcodespacerange\n3 beginbfchar\n<21> <0e14>\n<22> <0e35>\n<23> <0e01>\nendbfchar endcmap";
  const font = `<< /Type /Font /Subtype /Type1 /BaseFont /Courier /FirstChar 33 /LastChar 35 /Widths [600 0 600] /ToUnicode {o0} >>`;
  for (const x of [66, 72, 79]) {
    const drawn = `/Span << /ActualText <feff0e140e35> >> BDC BT /F9 16 Tf 72 742 Td <21> Tj ET BT /F9 16 Tf ${x} 745 Td <22> Tj ET EMC BT /F9 16 Tf 120 742 Td <23> Tj ET`;
    const r = await changed(pdf([{ drawn, keys: "/Resources << /Font << /F9 {o1} >> >>" }], { objects: [stream("", table), font] }), [{ blackOut: "\u0e14\u0e35" }]);
    expect([await texts(r.file), /<2[12]> Tj/u.test(all(r.file))]).toEqual([["\u0e01"], false]);
  }
  // The vowel of the letter before a name is drawn back over it from where the name begins, and is none of the name.
  const next = `/Span << /ActualText <feff0e140e35> >> BDC BT /F9 16 Tf 72 742 Td <21> Tj -100 Tz <22> Tj ET EMC 100 Tz BT /F9 16 Tf 81.6 742 Td <23> Tj ET`;
  const r = await changed(pdf([{ drawn: next, keys: "/Resources << /Font << /F9 {o1} >> >>" }], { objects: [stream("", table), font] }), [{ blackOut: "\u0e01" }]);
  expect([await texts(r.file), /<21> Tj -100 Tz <22> Tj/u.test(all(r.file))]).toEqual([["\u0e14\u0e35"], true]);
});

test("a name with an ending stays and is told, and a typeface's table of letters does not spell what went", async () => {
  const r = await changed(inScript(["Wren keeps the keys", "It is one of the Wrens"]), [{ blackOut: "Wren" }]);
  expect([await texts(r.file), r.notes.map((n) => [n.code, n.line])]).toEqual([["keeps the keys", "It is one of the Wrens"], [["typeface_numbered", null], ["longer_words", "p1"]]]);
  const table = /beginbfchar([\s\S]*?)endbfchar/u.exec(all(r.file))?.[1] ?? "";
  expect([...table.matchAll(/> <([\dA-F]{4})>/gu)].map((m) => String.fromCharCode(Number.parseInt(m[1] ?? "", 16))).join("")).toBe(" IWefhiknoprsty");
});

test("a pattern with the words, or under a box, is refused, whatever colour is set after it", async () => {
  const tile = stream("/Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 100 30] /XStep 100 /YStep 30 /Resources << /Font << /F1 3 0 R >> >>", "BT /F1 10 Tf 5 10 Td [(Kar) 20 (l Wren)] TJ ET");
  const file = pdf([{ text: [{ at: [72, 100], words: "Karl Wren" }], drawn: "/Pattern cs /P1 scn 0 G 0 0 595 600 re f 0 g", keys: "/Resources << /Font << /F1 3 0 R >> /Pattern << /P1 {o0} >> >>" }], { objects: [tile] });
  for (const edit of [{ blackOut: "Karl Wren" }, { blackOut: [[70, 400, 50, 20]], page: 1 }] satisfies PdfEdit[]) expect((await refused(file, [edit]))[0]).toMatchObject({ code: "not_provable", said: expect.stringContaining("pattern") });
});

test("a signed file is blacked out only where the caller lets the signature go", async () => {
  const signed = "/Subtype /Widget /FT /Sig /T (signed) /F 4 /V << /Type /Sig /Filter /Adobe.PPKLite /SubFilter /adbe.pkcs7.detached /Name (Ann Teal) /ByteRange [0 10 20 10] /Contents <00> >>";
  const file = pdf([{ text: [{ at: [72, 100], words: "The boat of Karl Wren" }], on: [{ box: [300, 300, 120, 16], keys: signed }] }]);
  const edits: PdfEdit[] = [{ blackOut: "Karl Wren" }];
  expect((await refused(file, edits))[0]?.code).toBe("signature_forbids");
  const r = await changed(file, edits, { breakSignature: true });
  expect([r.notes.map((n) => n.code), all(r.file).includes("ByteRange")]).toEqual([["signature_broken"], false]);
});

test("words are blacked out in the file as the other edits of the call leave it", async () => {
  const edits: PdfEdit[] = [{ blackOut: "Karl Wren" }, { page: 1, at: [72, 300], text: "Seen by Karl Wren" }, { pages: [2, 1] }];
  const r = await changed(FILE, edits);
  expect(all(r.file)).not.toMatch(/Karl Wren\b/u);
  // Nor does a change that another edit made say the words.
  const line = part(await reading(FILE), "words").find((l) => l.text.startsWith("The boat"))?.line ?? "";
  const other = await changed(FILE, [{ blackOut: "Karl Wren" }, { line, text: "The boat of Karl Wren is moored at the south berth." }, { pages: [2, 1] }]);
  expect([other.changes.some((c) => c.edit === 1), JSON.stringify(other.changes)]).toEqual([true, expect.not.stringMatching(/karl wren\b/iu)]);
  expect((await texts(r.file))[0]).toMatch(/^keeps the keys/u);
});

/** A page that is a picture, with a name in the title of the file and in a bookmark, and a page with words. */
const SCAN = pdf([{ drawn: "q 595 0 0 842 0 0 cm /Im0 Do Q", keys: "/Resources << /XObject << /Im0 {o0} >> >>" }, { text: [{ at: [72, 100], words: "Berths" }] }], {
  catalog: "/Outlines {o1} /Metadata {o3}",
  objects: [
    stream("/Type /XObject /Subtype /Image /Width 8 /Height 8 /ColorSpace /DeviceGray /BitsPerComponent 8", "a".repeat(64)),
    "<< /Type /Outlines /First {o2} /Last {o2} /Count 1 >>",
    "<< /Title (Absence of Karl Wren) /Parent {o1} /Dest [{p0} /Fit] >>",
    stream("/Type /Metadata /Subtype /XML", "<x><title>Absence of Karl Wren</title></x>"),
  ],
});

test("words go from the title and the bookmarks of a file with a scan, which is told as not searched", async () => {
  const box: PdfEdit = { blackOut: [[60, 95, 120, 20]], page: 1 };
  for (const edits of [[box, { blackOut: "Karl Wren" }], [{ blackOut: "Karl Wren" }]] satisfies PdfEdit[][]) {
    const r = await changed(SCAN, edits);
    expect([all(r.file).includes("Wren"), r.written, (await reading(r.file)).facts.outline.map((o) => o.title)]).toEqual([false, "whole", ["\u2026"]]);
    expect(r.notes.map((n) => [n.code, n.line])).toEqual([["page_unsearched", "p1"], ["properties_out", null], ["bookmarks_out", null]]);
    expect(r.changes.map((c) => [c.kind, c.page, c.was, c.edit])).toEqual([...(edits.length === 1 ? [] : [["blacked_out", 1, expect.stringContaining("a scan"), 0]]), ["text", null, "bookmark: Absence of \u2026", edits.length - 1]]);
  }
  // The box alone takes what is under it, and says that nobody has read it.
  const r = await changed(SCAN, [box]);
  expect([all(r.file).includes("Absence of Karl Wren"), r.notes.map((n) => [n.code, n.line])]).toEqual([true, [["picture_unread", "p1"]]]);
});

test("words that stand in the properties alone, or in a field, are gone from the file that is given back", async () => {
  const file = pdf([{ text: [{ at: [72, 100], words: "Berths" }], on: [{ box: [120, 88, 200, 16], keys: textField("owner", "Karl Wren") }] }]);
  const author = await changed(file, [{ blackOut: "Ann Teal" }]);
  expect([all(author.file).includes("Teal"), author.written, author.notes.map((n) => n.code)]).toEqual([false, "whole", ["properties_out"]]);
  // What a person sees of it is a change, and the answer does not say the words.
  expect(author.changes).toMatchObject([{ kind: "removed", part: "file", line: null, page: null, was: "author: \u2026", now: null, edit: 0 }]);
  const owner = await changed(file, [{ blackOut: "Ann Teal" }, { blackOut: "Karl Wren" }]);
  expect([/Teal|Wren/u.test(all(owner.file)), /Teal|Wren/u.test(JSON.stringify([owner.changes, owner.notes])), owner.changes.map((c) => [c.field, c.edit])]).toEqual([false, false, [["owner", 1], [null, 0]]]);
});

test("a property that is named by the words goes as a whole, in the file's list and in its metadata, and others stay", async () => {
  const xml = (keys: string): string => stream("/Type /Metadata /Subtype /XML", `<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF><rdf:Description><dc:title>Berths</dc:title><pdfx:Company>Slipway</pdfx:Company>${keys}</rdf:Description></rdf:RDF></x:xmpmeta>`);
  const objects = [xml("<pdfx:Karl\xe2\x86\x820020Wren>open</pdfx:Karl\xe2\x86\x820020Wren>")];
  const file = pdf([{ text: [{ at: [72, 100], words: "The boat of Karl Wren" }] }], { catalog: "/Metadata {o0}", objects, info: "/Karl#20Wren (open) /Company (Slipway)" });
  const r = await changed(file, [{ blackOut: "Karl Wren" }]);
  expect([/Karl|Wren/u.test(all(r.file)), all(r.file).includes("(Slipway)"), r.notes.map((n) => n.code)]).toEqual([false, true, ["properties_out"]]);
  for (const named of ["pdfx:Karl_x0020_Wren", "KarlWren", "Karl-Wren", "xmp:KarlWren", "pdf:Karl_Wren", "KarlWren:open"]) {
    const other = pdf([{ text: [{ at: [72, 100], words: "The boat of Karl Wren" }] }], { catalog: "/Metadata {o0}", objects: [xml(`<${named}>open</${named}>`)] });
    expect([named, /Karl|Wren/u.test(all((await changed(other, [{ blackOut: "Karl Wren" }])).file))]).toEqual([named, false]);
  }
  // Another name that ends as the one asked for does is another's, here too.
  const [name, longer] = ["\u179a\u17b8", "\u179f\u17d2\u179a\u17b8"];
  const utf8 = (text: string): string => Buffer.from(text, "utf8").toString("latin1");
  const khmer = await changed(pdf([{ text: [{ at: [72, 100], words: "Berths" }], on: [{ box: [300, 300, 20, 20], keys: `/Subtype /Text /Contents <feff179a17b8> /F 4` }] }], { catalog: "/Metadata {o0}", objects: [xml(`<dc:subject>${utf8(longer)}</dc:subject>`)] }), [{ blackOut: name }]);
  expect([part(await reading(khmer.file), "marks").length, all(khmer.file).includes(latin1(Buffer.from(longer, "utf8")))]).toEqual([0, true]);
  // A name of the format's own is none that somebody gave.
  const title = await changed(pdf([{ text: [{ at: [72, 100], words: "Title and Company" }] }], { catalog: "/Metadata {o0}", objects: [xml("")] }), [{ blackOut: "title" }]);
  expect([(await texts(title.file)).join(), title.notes, all(title.file).includes("<dc:title>Berths")]).toEqual(["and Company", [], true]);
});

test("the file lists nothing about what went from which somebody could try out the words", async () => {
  const drawn = "3f2504e0-4f89-41d3-9a0c-0305e82c3301";
  const digest = (name: string): string => createHash("sha256").update(name).digest("hex").slice(-12);
  const note = (name: string, k: number) => ({ box: [400, 90 + 40 * k, 20, 20] as const, keys: `/Subtype /Text /Contents (Ask Karl Wren) /NM (${name}) /F 4` });
  const names = [drawn, "Karl Wren", "20449173", `${drawn}-Karl Wren`, createHash("md5").update("Karl Wren").digest("hex"), "3f2504e0-4f89-31d3-9a0c-0305e82c3301"];
  const file = pdf([{ text: [{ at: [72, 100], words: "Karl Wren, 20449173" }], on: names.map(note) }], { info: "/Subject (Karl Wren) /Client (Karl Wren)" });
  const list = /\/AOBlacked \[([^\]]*)\]/u.exec(all((await changed(file, [{ blackOut: "Karl Wren" }])).file))?.[1] ?? "";
  expect([...list.matchAll(/\(([^)]*)\)/gu)].map((m) => m[1])).toEqual([digest(drawn), "Subject"]);
});

test("several texts in one edit are blacked out as by an edit for each, with boxes beside them, and one that is nowhere refuses it by its place", async () => {
  const list = await changed(FILE, [{ blackOut: ["Karl Wren", "north berth"] }]);
  const each = await changed(FILE, [{ blackOut: "Karl Wren" }, { blackOut: "north berth" }]);
  expect([await texts(list.file), list.notes, list.changes.map(({ edit, ...c }) => [edit, c])]).toEqual([await texts(each.file), each.notes, each.changes.map(({ edit: _, ...c }) => [0, c])]);
  const both = await changed(FILE, [{ blackOut: ["north berth", [70, 78, 200, 16]], page: 1 }]);
  expect((await texts(both.file)).join(" ")).toMatch(/^The boat of Karl Wren is moored at the Annual/u);
  const code = async (edit: unknown): Promise<unknown> => (await refused(FILE, [edit as PdfEdit])).map((x) => [x.edit, x.code, /number \d/u.exec(x.said)?.[0]]);
  expect(await code({ blackOut: ["Karl Wren", "Ann Teal of the club", "Ida Quill"] })).toEqual([[0, "words_not_found", "number 2"], [0, "words_not_found", "number 3"]]);
  expect(await code({ blackOut: ["Karl Wren", " "] })).toEqual([[0, "text_empty", "number 2"]]);
  expect(await code({ blackOut: ["Karl Wren", [70, 78, 200, 16]] })).toEqual([[0, "edit_unread", undefined]]);
  expect(await code({ blackOut: [] })).toEqual([[0, "text_empty", undefined]]);
  expect(await code({ blackOut: ["Karl Wren", 7] })).toEqual([[0, "box_unread", undefined]]);
});

/** What the notes say of words that were spelt otherwise: on which line, and in how many places. */
const spelt = (r: Awaited<ReturnType<typeof changed>>): unknown[] => r.notes.filter((n) => n.code === "other_spelling").map((n) => [n.line, /(\d+) place/u.exec(n.said)?.[1]]);

test.each([
  ["Li Wei", "LiWei"],
  ["LiWei", "Li Wei"],
  ["An Do", "Ando"],
])("a name goes wherever the file has it with other blanks, and a note says so: %s for %s", async (asked, has) => {
  const file = pdf([{ text: [{ at: [72, 100], words: `The boat of ${has} is here` }, { at: [72, 140], words: "Andorra and Liweiler stay" }], on: [{ box: [400, 90, 20, 20], keys: `/Subtype /Text /Contents (Ask ${has}) /F 4` }] }], {
    catalog: "/Outlines {o0}", objects: ["<< /Type /Outlines /First {o1} /Last {o1} /Count 1 >>", `<< /Title (Berth of ${has}) /Parent {o0} /Dest [{p0} /Fit] >>`], info: `/Subject (${has})`,
  });
  const r = await changed(file, [{ blackOut: asked }]);
  expect([(await texts(r.file)).join(" "), new RegExp(`${has}(?!\\p{L})`, "u").test(all(r.file))]).toEqual([expect.stringMatching(/^The boat of (is here Andorra and Liweiler stay|Andorra and Liweiler stay is here)$/u), false]);
  expect(spelt(r)).toEqual([["p1", "2"], [null, "2"]]);
  expect(spelt(await changed(file, [{ blackOut: has }]))).toEqual([]);
});

test("a name goes from the choices of a list, the subject and the rich text of a mark and the address of a link, and other spellings are told", async () => {
  const file = pdf([{ text: [{ at: [72, 100], words: "Owner" }], on: [
    { box: [120, 88, 200, 16], keys: "/Subtype /Widget /FT /Ch /Ff 131072 /T (owner) /F 4 /DA (/Helv 0 Tf 0 g) /Opt [(LiWei) (Ida Quill)]" },
    { box: [400, 90, 20, 20], keys: "/Subtype /Text /Contents (Li Wei) /Subj (To LiWei) /RC (<p>L\\355 Wei</p>) /F 4" },
    { box: [72, 300, 90, 12], keys: "/Subtype /Link /A << /S /URI /URI (https://club.example/liwei) >>" },
  ] }]);
  const r = await changed(file, [{ blackOut: "Li Wei" }]);
  expect([/wei/iu.test(all(r.file)), spelt(r), part(await reading(r.file), "fields").map((f) => f.choices.map((c) => c.value))]).toEqual([false, [["p1", "4"]], [["Ida Quill"]]]);
});

test("a name that a page's end parts goes from both pages, in any script, above the page's foot, and nothing else", async () => {
  const lines = (last: string): { at: [number, number]; words: string }[] => [{ at: [72, 100], words: "The lease of a berth goes on over two lines of the page and says" }, { at: [72, 114], words: last }, { at: [280, 800], words: "Lease 7" }];
  const file = pdf([{ text: lines("who has the keys of the boat, and that is Karl") }, { text: [{ at: [72, 40], words: "Lease 7" }, ...lines("nothing of the house.").slice(1, 2), { at: [72, 100], words: "Wren the elder, who keeps the shed at the slip and the crane, and" }] }]);
  const r = await changed(file, [{ blackOut: "Karl Wren" }]);
  expect([(await texts(r.file)).join(" | "), r.notes]).toEqual([expect.stringMatching(/that is \| Lease 7 \| Lease 7 \| the elder, who/u), []]);
  // Running text goes on past a page that is a picture, and a row of a table cell by cell.
  const picture = pdf([{ text: lines("who has the keys of the boat, and that is Karl") }, { drawn: "0.5 g 72 200 400 400 re f" }, { text: [{ at: [72, 60], words: "Berths let" }, { at: [72, 100], words: "Wren the elder, who keeps the shed at the slip and the crane" }] }]);
  expect((await texts((await changed(picture, [{ blackOut: "Karl Wren" }])).file)).join(" ")).not.toMatch(/Karl|Wren/u);
  const row = (cells: readonly string[], y: number): { at: [number, number]; words: string }[] => cells.flatMap((words, k) => (words === "" ? [] : [{ at: [72 + 100 * k, y] as [number, number], words }]));
  const table = pdf([{ text: [...row(["Owner", "Berth", "Fee"], 700), ...row(["Ida Quill", "12", "5"], 714), ...row(["Karl", "13", "6"], 728)] }, { text: [...row(["Wren", "", ""], 80), ...row(["Ann Moss", "14", "7"], 94)] }]);
  expect((await texts((await changed(table, [{ blackOut: "Karl Wren" }])).file)).join(" ")).not.toMatch(/Karl|Wren/u);
  // In a script without blanks it is parted anywhere.
  const letters = "\u7acb\u4f1a\u4eba\u306f\u5c71\u7530\u592a\u90ce\u3068\u3059\u308b";
  const map = `begincmap 1 begincodespacerange <00> <ff> endcodespacerange\n${letters.length} beginbfchar\n${[...letters].map((c, k) => `<${(33 + k).toString(16)}> <${c.charCodeAt(0).toString(16)}>`).join("\n")}\nendbfchar endcmap`;
  const drawn = (from: number, to: number, y: number): string => `BT /F9 11 Tf 72 ${y} Td <${[...letters.slice(from, to)].map((c) => (33 + letters.indexOf(c)).toString(16)).join("")}> Tj ET`;
  const keys = "/Resources << /Font << /F9 {o1} >> >>";
  const two = pdf([{ drawn: drawn(0, 6, 62), keys }, { drawn: drawn(6, 11, 762), keys }], { objects: [stream("", map), `<< /Type /Font /Subtype /Type1 /BaseFont /Courier /FirstChar 33 /LastChar 255 /Widths [${Array(223).fill(600).join(" ")}] /ToUnicode {o0} >>`] });
  expect(await texts((await changed(two, [{ blackOut: "\u5c71\u7530\u592a\u90ce" }])).file)).toEqual(["\u7acb\u4f1a\u4eba\u306f", "\u3068\u3059\u308b"]);
});

test("where what is left of a line would say the name anew it goes too, and the letters beside it are told", async () => {
  const r = await changed(inScript(["\uae40\uc9c0 \uc9c0\uc218 \uc218\uc544"]), [{ blackOut: "\uc9c0\uc218" }]);
  expect([(await texts(r.file)).join(" "), r.notes.filter((n) => n.code === "letters_beside").map((n) => [n.line, /\d+ letters/u.exec(n.said)?.[0]])]).toEqual(["\uae40 \uc544", [["p1", "2 letters"]]]);
});

test("a letter that is drawn in pieces, another letter between them, is read once and goes whole", async () => {
  // As word processors print Thai: the mark says \u0e1c\u0e39\u0e49 for two pieces, and the next letter begins before the second.
  const table = "begincmap 1 begincodespacerange <00> <ff> endcodespacerange\n4 beginbfchar\n<21> <0e1c0e39>\n<22> <0e49>\n<23> <0e40>\n<24> <0e2d>\nendbfchar endcmap";
  const font = "<< /Type /Font /Subtype /Type1 /BaseFont /Courier /FirstChar 33 /LastChar 36 /Widths [560 0 380 580] /ToUnicode {o0} >>";
  const at = (x: number, y: number, code: string): string => `BT /F9 11 Tf ${x} ${y} Td <${code}> Tj ET`;
  const drawn = `/Span << /ActualText <feff0e1c0e390e49> >> BDC ${at(72, 742, "21")} ${at(78.3, 740.7, "22")} EMC ${at(78.2, 742, "23")} ${at(82.4, 742, "24")}`;
  const file = pdf([{ drawn, keys: "/Resources << /Font << /F9 {o1} >> >>" }], { objects: [stream("", table), font] });
  expect(await texts(file)).toEqual(["\u0e1c\u0e39\u0e49\u0e40\u0e2d"]);
  const r = await changed(file, [{ blackOut: "\u0e1c\u0e39\u0e49\u0e40\u0e2d" }]);
  expect([await texts(r.file), /<2[1-4]> Tj/u.test(all(r.file))]).toEqual([[], false]);
});

test("a note's number between the parts of a name does not part it, and a line that runs to the left goes on over a page's end", async () => {
  const noted = pdf([{ drawn: "BT /F1 11 Tf 72 742 Td (Paid by Karl) Tj /F1 6 Tf 4 Ts (1) Tj 0 Ts /F1 11 Tf ( Wren, and 12 others) Tj ET", on: [{ box: [300, 300, 20, 20], keys: "/Subtype /Text /F 4 /Contents (Karl\\271 Wren)" }] }]);
  const r = await changed(noted, [{ blackOut: "Karl Wren" }]);
  expect([(await texts(r.file)).join(""), part(await reading(r.file), "marks")]).toEqual([expect.not.stringMatching(/[KW]/u), []]);
  // The letters of a Hebrew line are drawn from its left end, the last one first.
  const letters = [..."\u05e9\u05dc\u05d5\u05dd \u05d3\u05d5\u05d3\u05dc\u05d9"];
  const codes = [...new Set(letters)];
  const hex = (ch: string): string => (33 + codes.indexOf(ch)).toString(16);
  const table = `begincmap 1 begincodespacerange <00> <ff> endcodespacerange\n${codes.length} beginbfchar\n${codes.map((c) => `<${hex(c)}> <${c.charCodeAt(0).toString(16).padStart(4, "0")}>`).join("\n")}\nendbfchar endcmap`;
  const line = (text: string, y: number): string => `BT /F9 11 Tf ${300 - 6.6 * text.length} ${y} Td <${[...text].reverse().map(hex).join("")}> Tj ET`;
  const keys = "/Resources << /Font << /F9 {o1} >> >>";
  const file = pdf([{ drawn: line("\u05e9\u05dc\u05d5\u05dd \u05d3\u05d5\u05d3", 62), keys }, { drawn: line("\u05dc\u05d5\u05d9 \u05e9\u05dc\u05d5\u05dd", 762), keys }], { objects: [stream("", table), `<< /Type /Font /Subtype /Type1 /BaseFont /Courier /FirstChar 33 /LastChar 255 /Widths [${Array(223).fill(600).join(" ")}] /ToUnicode {o0} >>`] });
  expect((await texts((await changed(file, [{ blackOut: "\u05d3\u05d5\u05d3 \u05dc\u05d5\u05d9" }])).file)).map((t) => [...t].sort().join("").trim())).toEqual(Array(2).fill([..."\u05e9\u05dc\u05d5\u05dd"].sort().join("")));
});

test("a word that was asked for as one does not take ordinary words with its letters, on a page or in a mark, and what stays is told", async () => {
  const note = (words: string): { box: [number, number, number, number]; keys: string } => ({ box: [400, 90, 20, 20], keys: `/Subtype /Text /Contents (${words}) /F 4` });
  const file = pdf([{ text: [{ at: [72, 100], words: "Ina lives in a house, and I NA as well" }], on: [note("Put it in a box"), note("The Inas")] }]);
  const r = await changed(file, [{ blackOut: "Ina" }]);
  expect([(await texts(r.file)).join(" "), part(await reading(r.file), "marks").map((m) => m.words), r.notes.map((n) => [n.code, n.line])]).toEqual(["lives in a house, and as well", ["Put it in a box", "The Inas"], [["ordinary_words", "p1"], ["ordinary_words", null], ["other_spelling", "p1"]]]);
  expect((await changed(pdf([{ text: [{ at: [72, 100], words: "Karl signs" }], on: [note("The Karls")] }]), [{ blackOut: "Karl" }])).notes.map((n) => [n.code, n.line])).toEqual([["longer_words", null]]);
});

test("few figures are a number where they stand together alone, and a name that only runs over from word to word is no longer one", async () => {
  const cells = pdf([{ text: [{ at: [72, 100], words: "1" }, { at: [72, 120], words: "2" }, { at: [72, 160], words: "12 boats and 1 2 3 of them" }] }]);
  expect((await texts((await changed(cells, [{ blackOut: "12" }])).file)).join(" ")).toBe("1 2 boats and 1 2 3 of them");
  const parted = pdf([{ text: [{ at: [72, 100], words: "He lives in Essex" }, { at: [72, 140], words: "Ask Ines" }] }]);
  const r = await changed(parted, [{ blackOut: "Ines" }]);
  expect([(await texts(r.file)).join(" "), r.notes]).toEqual(["He lives in Essex Ask", []]);
});

test("a name goes from a line that is drawn again a little beside, as a shadow is, and one that a field is called by as a part of another refuses", async () => {
  for (const by of [0.3, 3]) {
    const line = (d: number): string => `BT /F1 11 Tf ${72 + d} ${742 - d} Td (Paid by Karl Wren today) Tj ET`;
    expect((await texts((await changed(pdf([{ drawn: `0.6 g ${line(by)} 0 g ${line(0)}` }]), [{ blackOut: "Karl Wren" }])).file)).join("")).not.toMatch(/[KW]/u);
  }
  const field = pdf([{ text: [{ at: [72, 100], words: "Karl Wren signs" }], on: [{ box: [300, 300, 90, 14], keys: "/Subtype /Widget /FT /Tx /T (Wren) /Parent {o0} /F 4" }] }], { objects: ["<< /T (Karl) /Kids [{m0}] >>"], catalog: "/AcroForm << /Fields [{o0}] >>" });
  expect((await refused(field, [{ blackOut: "Karl Wren" }]))[0]).toMatchObject({ code: "not_provable", said: expect.stringContaining("the name of a field") });
});

test("a name whose letters are each drawn twice goes, and on a slanted line the letters beside it stay", async () => {
  const widths: Readonly<Record<string, number>> = { K: 667, a: 556, r: 333, l: 222, " ": 278, W: 944, e: 556, n: 556 };
  let x = 72;
  const twice = [..."Karl Wren"].map((ch) => {
    const at = x;
    x += (widths[ch] ?? 0) * 0.011;
    return ch === " " ? "" : [at, at + 1.4].map((left) => `BT /F1 11 Tf ${left.toFixed(2)} 742 Td (${ch}) Tj ET`).join(" ");
  });
  expect(await texts((await changed(pdf([{ drawn: twice.join(" ") }]), [{ blackOut: "Karl Wren" }])).file)).toEqual([]);
  const slanted = pdf([{ drawn: "BT /F1 11 Tf 0.866 0.5 -0.5 0.866 100 400 Tm (Told by Karl Wren, that is all of it) Tj ET" }]);
  const r = await changed(slanted, [{ blackOut: "Karl Wren" }]);
  expect([[...(await texts(r.file)).join("").replace(/\s/gu, "")].sort().join(""), r.notes]).toEqual([[..."Toldby,thatisallofit"].sort().join(""), []]);
});

test("a file that has the words where nothing takes them out, as in the name of a button's state or a photograph's remarks, is not given back", async () => {
  const text = [{ at: [72, 100] as const, words: "Paid by Wren" }];
  const state = pdf([{ text, on: [{ box: [72, 120, 12, 12], keys: "/Subtype /Widget /FT /Btn /T (payer) /V /Off /AS /Off /F 4 /AP << /N << /Wren {o0} /Off {o1} >> >>" }] }], { objects: BOX_LOOKS });
  const photo = pdf([{ text, drawn: `q 80 0 0 80 100 ${842 - 280} cm /Im0 Do Q`, keys: "/Resources << /XObject << /Im0 {o0} >> /Font << /F1 3 0 R >> >>" }], {
    objects: [stream("/Type /XObject /Subtype /Image /Width 8 /Height 8 /ColorSpace /DeviceGray /BitsPerComponent 8 /Filter /DCTDecode", "\xff\xd8\xff\xe1 Taken by Wren in May \xff\xd9")],
  });
  const packed = pdf([{ text, drawn: `q 80 0 0 80 100 ${842 - 280} cm /Im0 Do Q`, keys: "/Resources << /XObject << /Im0 {o0} >> /Font << /F1 3 0 R >> >>" }], {
    objects: [stream("/Type /XObject /Subtype /Image /Width 8 /Height 8 /ColorSpace /DeviceGray /BitsPerComponent 8 /Filter [/FlateDecode /DCTDecode]", deflateSync(Buffer.from("\xff\xd8\xff\xe1 Exif\0\0W\0r\0e\0n\0\xff\xd9", "latin1")).toString("latin1"))],
  });
  for (const file of [state, photo, packed]) expect((await refused(file, [{ blackOut: "Wren" }]))[0]).toMatchObject({ edit: 0, code: "not_provable", said: expect.stringContaining("on page 1") });
  // The remark may be written otherwise than the page.
  const remark = pdf([{ text: [{ at: [72, 100], words: "Paid by Karl Wren" }], drawn: `q 80 0 0 80 100 ${842 - 280} cm /Im0 Do Q`, keys: "/Resources << /XObject << /Im0 {o0} >> /Font << /F1 3 0 R >> >>" }], {
    objects: [stream("/Type /XObject /Subtype /Image /Width 8 /Height 8 /ColorSpace /DeviceGray /BitsPerComponent 8 /Filter /DCTDecode", "\xff\xd8\xff\xfe\0\x18Taken by K\xe1rl Wren \xff\xd9")],
  });
  for (const words of ["Karl Wren", "KarlWren"]) expect((await refused(remark, [{ blackOut: words }]))[0]?.code).toBe("not_provable");
  // A word that the format has for itself is none of these.
  const page = pdf([{ text: [{ at: [72, 100], words: "Page Title Font Image" }] }]);
  for (const words of ["Page", "Title", "Font", "Image"]) expect((await texts((await changed(page, [{ blackOut: words }])).file)).join(" ").split(" ")).toEqual(["Page", "Title", "Font", "Image"].filter((w) => w !== words));
});

test("what cannot be found, searched or placed is refused with why", async () => {
  const code = async (edit: unknown, file = FILE): Promise<string | undefined> => (await refused(file, [edit as PdfEdit]))[0]?.code;
  expect(await code({ blackOut: "Ann Teal of the club" })).toBe("words_not_found");
  expect(await code({ blackOut: "north berth", page: 2 })).toBe("words_not_found");
  expect(await code({ blackOut: [[700, 10, 20, 20]], page: 1 })).toBe("place_outside");
  expect(await code({ blackOut: [[10, 10, 20, 20]] })).toBe("edit_unread");
  expect(await code({ blackOut: " " })).toBe("text_empty");
  // What another program keeps in the file goes with what is blacked out, and is no sign that the words were there.
  expect(await code({ blackOut: "Karl Wrne" }, pdf([{ text: [{ at: [72, 100], words: "Karl Wren" }] }], { catalog: "/PieceInfo << /X << /Private (x) >> >>" }))).toBe("words_not_found");
  expect(await code({ blackOut: "Ida Quill" }, SCAN)).toBe("page_unsearched");
  expect(await code({ blackOut: "Karl Wren", page: 1 }, SCAN)).toBe("page_unsearched");
});
