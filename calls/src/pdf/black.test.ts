// Words and what stands under a box blacked out: gone from the pages, the pictures and every copy in the file, or refused.
import { createHash } from "node:crypto";
import { inflateSync } from "node:zlib";
import { expect, test } from "vitest";
import { pdfiumEngine, pdfiumHere } from "@agentic-office/runtime/pdf";
import { decodePng } from "@agentic-office/service/core/pdf/projection";
import type { PdfEdit } from "../index.ts";
import { allSaid, changed, everything, latin1, noted, part, reading, refused, said, texts, values } from "./testing/calls.ts";
import { BOX_LOOKS, eastAsian, inScript, lettered, pdf, stream, textField } from "./testing/pdf.ts";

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

test("words are blacked out wherever the pages have them, or on one of them, whole words in any letters and over a line's end", async () => {
  const r = await changed(FILE, [{ blackOut: "Karl Wren" }]);
  expect(said(r.changes)).toEqual([
    { kind: "blacked_out", was: "The boat of \u2026 is moored at the north berth.", now: "The boat of is moored at the north berth.", edit: 0 },
    { kind: "blacked_out", was: "Annual dues are paid by \u2026 in May.", now: "Annual dues are paid by in May.", edit: 0 },
    { kind: "blacked_out", was: expect.stringMatching(/^\u2026 keeps the keys with \u2026 the elder/u), now: expect.stringMatching(/^keeps the keys with the elder, not with Karl Wrenner\.$/u), edit: 0 },
  ]);
  expect(r.written).toBe("whole");
  expect((await texts(r.file)).join(" ")).not.toMatch(/karl wren\b/iu);
  const one = await changed(FILE, [{ blackOut: "Karl Wren", page: 2 }]);
  expect([(await texts(one.file))[1], one.changes.map((c) => [c.kind, c.page])]).toEqual(["The boat of Karl Wren is moored at the north berth.", [["blacked_out", 2]]]);
});

test("what stands under a box goes, also what nobody sees, and its copies in the properties, bookmarks and attached files", async () => {
  const file = pdf([{ text: [{ at: [72, 130], words: "The boat of Karl Wren" }], drawn: `1 1 1 rg BT /F1 11 Tf 80 ${842 - 128} Td (secret white) Tj ET 0 g BT 3 Tr /F1 11 Tf 90 ${842 - 131} Td (secret unseen) Tj ET 0 Tr` }], {
    catalog: "/Outlines {o0} /Names << /EmbeddedFiles << /Names [(a) {o2}] >> >>",
    objects: ["<< /Type /Outlines /First {o1} /Last {o1} /Count 1 >>", "<< /Title (Karl Wren) /Parent {o0} /Dest [{p0} /Fit] >>", "<< /Type /Filespec /F (copy.txt) /EF << /F {o3} >> >>", stream("/Type /EmbeddedFile", "The boat of Karl Wren"), "<< /Author (Karl Wren) >>"],
  });
  const r = await changed(file, [{ blackOut: [[70, 118, 200, 16]], page: 1 }]);
  expect(await texts(r.file)).toEqual([]);
  expect(everything(r.file)).not.toMatch(/Wren|secret|copy\.txt/u);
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

/** A photograph of 24 by 16 pixels, a red, a blue and a yellow third beside each other. */
const PHOTO = "/9j/4AAQSkZJRgABAQAAAAAAAAD/2wBDAAoHBwgHBgoICAgLCgoLDhgQDg0NDh0VFhEYIx8lJCIfIiEmKzcvJik0KSEiMEExNDk7Pj4+JS5ESUM8SDc9Pjv/2wBDAQoLCw4NDhwQEBw7KCIoOzs7Ozs7Ozs7Ozs7Ozs7Ozs7Ozs7Ozs7Ozs7Ozs7Ozs7Ozs7Ozs7Ozs7Ozs7Ozs7Ozv/wAARCAAQABgDAREAAhEBAxEB/8QAFgABAQEAAAAAAAAAAAAAAAAABwQF/8QAFBABAAAAAAAAAAAAAAAAAAAAAP/EABYBAQEBAAAAAAAAAAAAAAAAAAcGBf/EABQRAQAAAAAAAAAAAAAAAAAAAAD/2gAMAwEAAhEDEQA/AMliLpQQxOQg2sxqoVKoIYnIQbWb/9k=";

test("a photograph stays one, black under the box and in its other colours beside it, and what let it show through goes there too", async () => {
  const photo = Buffer.from(PHOTO, "base64").toString("latin1");
  const file = pdf([{ drawn: `q 240 0 0 160 100 ${842 - 360} cm /Im0 Do Q`, keys: "/Resources << /XObject << /Im0 {o0} >> /Font << /F1 3 0 R >> >>" }], {
    objects: [
      stream("/Type /XObject /Subtype /Image /Width 24 /Height 16 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /SMask {o1}", photo),
      stream("/Type /XObject /Subtype /Image /Width 24 /Height 16 /ColorSpace /DeviceGray /BitsPerComponent 8", "\xff".repeat(100) + "\0".repeat(4) + "\xff".repeat(280)),
    ],
  });
  const r = await changed(file, [{ blackOut: [[100, 200, 80, 160]], page: 1 }]);
  expect([latin1(r.file).includes("/DCTDecode"), latin1(r.file).includes(photo)]).toEqual([true, false]);
  // How much each pixel shows, in rows with what each differs in from the one over it: all of every one.
  expect(everything(r.file)).toContain(`\x02${"\xff".repeat(24)}${`\x02${"\0".repeat(24)}`.repeat(15)}`);
  const doc = await pdfiumEngine(pdfiumHere()).open(r.file, 10_000);
  if ("refused" in doc) throw new Error(doc.refused);
  const drawn = decodePng(await doc.render(0, { longSidePx: 842, clip: null, withForms: false }));
  doc.close();
  const colour = (x: number, y: number): number[] => [...drawn.rgb.subarray(3 * (y * drawn.width + x), 3 * (y * drawn.width + x) + 3)].map((v) => 50 * Math.round(v / 50));
  expect([colour(145, 245), colour(140, 340), colour(220, 280), colour(300, 280)]).toEqual([[0, 0, 0], [0, 0, 0], [50, 100, 200], [250, 200, 50]]);
});

test("a name goes from all that says it beside the pages: what is read aloud, a field's hint, a layer, an article, the pages' numbers, and what stood under a box is described no more", async () => {
  const file = pdf([{ drawn: `/P << /MCID 0 >> BDC BT /F1 11 Tf 72 ${842 - 100} Td (The boat of Karl Wren) Tj ET EMC /P << /MCID 1 >> BDC BT /F1 11 Tf 72 ${842 - 130} Td (Berth nine) Tj ET EMC`, on: [{ box: [300, 300, 90, 14], keys: textField("payer", "", "/TU (What Karl Wren pays)") }] }], {
    catalog: "/StructTreeRoot {o0} /OCProperties << /OCGs [{o3}] /D << /Order [{o3}] >> >> /Threads [{o4}] /PageLabels << /Nums [0 << /P (Karl Wren ) /S /D >>] >>",
    objects: [
      "<< /Type /StructTreeRoot /K [{o1} {o2}] >>",
      "<< /Type /StructElem /S /P /P {o0} /Pg {p0} /K 0 /T (Of Karl Wren) /Alt (Whose boat it is) >>",
      "<< /Type /StructElem /S /Figure /P {o0} /Pg {p0} /K 1 /Alt (Drawn by Karl Wren) >>",
      "<< /Type /OCG /Name (Boats of Karl Wren) >>",
      "<< /Type /Thread /I << /Title (About Karl Wren) /Author (Ann Teal) >> /F {o5} >>",
      "<< /Type /Bead /T {o4} /P {p0} /R [0 0 100 100] /N {o5} /V {o5} >>",
    ],
  });
  const named = await changed(file, [{ blackOut: "Karl Wren" }]);
  expect(everything(named.file)).not.toMatch(/Karl|Whose boat/u);
  expect(named.notes.map((n) => n.code).sort()).toEqual(["layers_out", "page_labels_out", "properties_out", "read_aloud_out"]);
  const boxed = await changed(file, [{ blackOut: [[60, 120, 200, 14]], page: 1 }]);
  expect([/Berth nine|Drawn by/u.test(everything(boxed.file)), everything(boxed.file).includes("Whose boat it is")]).toEqual([false, true]);
});

test("a drawing under a box goes, one that reaches past it is refused with a box that takes it, and rules of a table stay", async () => {
  const signature = `1 w 100 ${842 - 200} m 130 ${842 - 260} 160 ${842 - 140} 200 ${842 - 210} c S 0.5 w 60 ${842 - 205} m 400 ${842 - 205} l S`;
  const file = pdf([{ drawn: signature }]);
  const [no] = await refused(file, [{ blackOut: [[95, 190, 25, 20]], page: 1 }]);
  expect(no).toMatchObject({ edit: 0, code: "not_provable" });
  const box = JSON.parse(/\[[\d., -]+\]/u.exec(no?.said ?? "")?.[0] ?? "[]") as [number, number, number, number];
  const r = await changed(file, [{ blackOut: [box], page: 1 }]);
  const drawn = everything(r.file);
  expect([/ c S/u.test(drawn), drawn.includes("400 637 l S")]).toEqual([false, true]);
  // A straight one is cut off at the box, so that no end or corner of it tells what was under it.
  const straight = pdf([{ drawn: `0.2 g 100 ${842 - 300} 20 57.123 re f 0.5 w 60 ${842 - 235} m 140.25 ${842 - 235} l S` }]);
  const left = everything((await changed(straight, [{ blackOut: [[90, 230, 60, 30]], page: 1 }])).file);
  expect(left).not.toMatch(/57\.123|140\.25/u);
  expect(left).toMatch(/100 542 m 120 542 l 120 582 l 100 582 l h[\s\S]*60 607 m 90 607 l/u);
});

test("nothing in the content tells which letters went: one gap for all of them, and no text of a mark round them", async () => {
  const y = 842 - 130;
  const file = pdf([{ drawn: `BT /F1 11 Tf 72 ${y} Td (The boat of ) Tj /Span << /MCID 0 /ActualText (Karl Wren) >> BDC [(Ka) 20 (rl Wren)] TJ EMC ( is here) Tj ET /Artifact << /Contents (Karl Wren, draft) >> BDC 10 10 5 5 re f EMC % Karl Wren\n` }]);
  const content = everything((await changed(file, [{ blackOut: "Karl Wren" }])).file);
  expect(content).not.toMatch(/Karl|ActualText|draft/u);
  expect(content).toMatch(/\(The boat of \) Tj\s+\/Span <<\/MCID 0>> BDC\s+\[-[\d.]+\] TJ\s+EMC \( is here\) Tj/u);
});

test("what a page no longer draws is not kept for another page that has the same list of pictures and forms", async () => {
  const form = stream("/Type /XObject /Subtype /Form /BBox [0 0 595 842] /Resources << /Font << /F1 3 0 R >> >>", `BT /F1 11 Tf 72 ${842 - 102} Td (Karl Wren) Tj ET`);
  const picture = stream("/Type /XObject /Subtype /Image /Width 8 /Height 8 /ColorSpace /DeviceGray /BitsPerComponent 8", "SECRET".padEnd(64, "x"));
  const file = pdf([{ drawn: `/Fm0 Do q 80 0 0 16 300 ${842 - 106} cm /Im0 Do Q`, keys: "/Resources {o2}" }, { text: [{ at: [72, 100], words: "Page two" }], keys: "/Resources {o2}" }], { objects: [form, picture, "<< /Font << /F1 3 0 R >> /XObject << /Fm0 {o0} /Im0 {o1} >> >>"] });
  const r = await changed(file, [{ blackOut: "Karl Wren" }, { blackOut: [[295, 85, 100, 30]], page: 1 }]);
  expect(everything(r.file)).not.toMatch(/Karl|SECRET/u);
  expect(await texts(r.file)).toEqual(["Page two"]);
});

test("a stamp and a field that show the words in their drawing alone go too, and a mark that stands in the page's own list", async () => {
  const look = "BT /F1 10 Tf 2 4 Td (Seen by Karl Wren) Tj ET";
  const file = pdf([{ text: [{ at: [72, 100], words: "Karl Wren and the club" }], on: [{ box: [300, 300, 120, 16], keys: "/Subtype /Stamp /F 4", look }, { box: [300, 340, 120, 16], keys: textField("seen"), look }] }]);
  const r = await changed(file, [{ blackOut: "Karl Wren" }]);
  expect(everything(r.file)).not.toMatch(/Karl/u);
  expect(part(await reading(r.file), "fields").map((f) => f.field)).toEqual(["seen"]);
  const own = pdf([{ text: [{ at: [72, 300], words: "The club" }], keys: `/Annots [<< /Type /Annot /Subtype /Link /Rect [72 ${842 - 106} 200 ${842 - 92}] /A << /S /URI /URI (https://club.example/?of=Wren) >> >>]` }]);
  expect(everything((await changed(own, [{ blackOut: [[70, 90, 200, 16]], page: 1 }])).file)).not.toMatch(/club\.example/u);
});

test.each([
  ["\u738b\u5c0f\u660e", "\u88ab\u544a\u738b\u5c0f\u660e\u4e8e\u4e94\u6708", ["\u88ab\u544a", "\u4e8e\u4e94\u6708"]],
  ["\uae40\ucca0\uc218", "\ud53c\uace0 \uae40\ucca0\uc218\ub294", ["\ud53c\uace0", "\ub294"]],
  ["\u0e2a\u0e21\u0e0a\u0e32\u0e22", "\u0e19\u0e32\u0e22\u0e2a\u0e21\u0e0a\u0e32\u0e22\u0e08\u0e48\u0e32\u0e22", ["\u0e19\u0e32\u0e22", "\u0e08\u0e48\u0e32\u0e22"]],
])("a name is found within a sentence of its script: %s", async (name, sentence, rest) => {
  expect((await texts((await changed(inScript([sentence]), [{ blackOut: name }])).file)).join(" ").split(/\s+/u)).toEqual(rest);
});

// A syllable is one letter, and so is a letter with the vowels and marks at it: a name that begins like another is another.
test.each([
  ["Korean", "\ubc15\uc9c0\uc218", "\ubc15\uc9c0\uc21c"],
  ["Thai, a vowel over the letter", "\u0e21\u0e32\u0e19", "\u0e21\u0e32\u0e19\u0e35"],
  ["Latin, its accent drawn by itself", "Chloe", "Chloe\u0308lla"],
])("a name that begins like the one asked for stays, on the page and in a mark: %s", async (_, name, other) => {
  const file = (await changed(inScript([name, other]), [{ mark: "note", page: 1, at: [400, 100], words: other }])).file;
  const left = async (words: string): Promise<unknown> => (async (f) => [await texts(f), await noted(f)])((await changed(file, [{ blackOut: words }])).file);
  expect([await left(name), await left(other)]).toEqual([[[other], [other]], [[name], []]]);
});

/** A bookmark with these words. */
const marked = (title: string): { catalog: string; objects: string[] } => ({ catalog: "/Outlines {o0}", objects: ["<< /Type /Outlines /First {o1} /Last {o1} /Count 1 >>", `<< /Title (${title}) /Parent {o0} /Dest [{p0} /Fit] >>`] });

test("a name goes with other accents and other blanks than it was asked for with, and a note says on which page and how often, but not the name", async () => {
  const spelt = async (file: Uint8Array, ...words: readonly string[]): Promise<unknown> => {
    const r = await changed(file, words.map((blackOut) => ({ blackOut })));
    return [await texts(r.file), r.notes.filter((n) => n.code === "other_spelling").map((n) => [n.line, /(\d+) place/u.exec(n.said)?.[1]]), /chlo|wr[e\u00e9]n|li ?wei/iu.test(allSaid(r))];
  };
  const accents = pdf([{ text: [{ at: [72, 100], words: "Chlo\u00eb Wr\u00e9n and CHLOE WREN" }, { at: [72, 140], words: "Chloe Wr\u00e9n" }], on: [{ box: [120, 288, 200, 16], keys: textField("owner", "Chlo\u00eb Wren") }] }], marked("Chlo\u00eb Wren"));
  expect(await spelt(accents, "Chloe Wren")).toEqual([["and"], [["p1", "3"], [null, "1"]], false]);
  // As it was asked for by one edit or another.
  expect(await spelt(accents, "Chloe Wren", "Chlo\u00eb Wren", "Chlo\u00eb Wr\u00e9n", "Chloe Wr\u00e9n")).toEqual([["and"], [], false]);
  const blanks = pdf([{ text: [{ at: [72, 100], words: "The boat of LiWei is here" }, { at: [72, 200], words: "Liweiler stays" }] }], marked("Berth of LiWei"));
  expect(await spelt(blanks, "Li Wei")).toEqual([["The boat of", "Liweiler stays", "is here"], [["p1", "1"], [null, "1"]], false]);
});

test("a number goes only as a whole, and letters of a typeface that is not read are not guessed at", async () => {
  // Of these letters the file has another width than is known here: one beside the number goes with it, and is told.
  const wide = [..."\u756a\u53f7\u306f20449173\u3067\u3059\u3002"].map((c) => c.charCodeAt(0).toString(16).padStart(4, "0")).join("");
  const r = await changed(eastAsian("UniGB-UCS2-H", wide), [{ blackOut: "20449173" }]);
  expect([(await texts(r.file)).join("").replaceAll(" ", ""), r.notes.map((n) => [n.code, n.line])]).toEqual(["\u756a\u53f7\u3067\u3059\u3002", [["letters_beside", "p1"]]]);
  // One byte for a figure and two for the others: that is not read here.
  expect((await refused(eastAsian("90ms-RKSJ-H", "94d48d8682cd3230343439313782c582b78142"), [{ blackOut: "2044917" }]))[0]).toMatchObject({ code: "not_provable" });
  // Few figures are a number where they stand together alone.
  const cells = pdf([{ text: [{ at: [72, 100], words: "1" }, { at: [72, 120], words: "2" }, { at: [72, 160], words: "12 boats and 1 2 3 of them" }] }]);
  expect((await texts((await changed(cells, [{ blackOut: "12" }])).file)).join(" ")).toBe("1 2 boats and 1 2 3 of them");
});

test("a signed file is blacked out only where the caller lets the signature go", async () => {
  const signed = "/Subtype /Widget /FT /Sig /T (signed) /F 4 /V << /Type /Sig /Filter /Adobe.PPKLite /SubFilter /adbe.pkcs7.detached /Name (Ann Teal) /ByteRange [0 10 20 10] /Contents <00> >>";
  const file = pdf([{ text: [{ at: [72, 100], words: "The boat of Karl Wren" }], on: [{ box: [300, 300, 120, 16], keys: signed }] }]);
  const edits: PdfEdit[] = [{ blackOut: "Karl Wren" }];
  expect((await refused(file, edits))[0]?.code).toBe("signature_forbids");
  const r = await changed(file, edits, { breakSignature: true });
  expect([r.notes.map((n) => n.code), everything(r.file).includes("ByteRange")]).toEqual([["signature_broken"], false]);
});

test("words are blacked out in the file as the other edits of the call leave it", async () => {
  const edits: PdfEdit[] = [{ blackOut: "Karl Wren" }, { page: 1, at: [72, 300], text: "Seen by Karl Wren" }, { pages: [2, 1] }];
  const r = await changed(FILE, edits);
  expect(everything(r.file)).not.toMatch(/Karl Wren\b/u);
  // Nor does a change that another edit made say the words.
  const line = part(await reading(FILE), "words").find((l) => l.text.startsWith("The boat"))?.line ?? "";
  const other = await changed(FILE, [{ blackOut: "Karl Wren" }, { line, text: "The boat of Karl Wren is moored at the south berth." }, { pages: [2, 1] }]);
  expect([other.changes.some((c) => c.edit === 1), JSON.stringify(other.changes)]).toEqual([true, expect.not.stringMatching(/karl wren\b/iu)]);
  expect((await texts(r.file))[0]).toMatch(/^keeps the keys/u);
});

/** A page that is a picture, and a page with words. */
const SCAN = pdf([{ drawn: "q 595 0 0 842 0 0 cm /Im0 Do Q", keys: "/Resources << /XObject << /Im0 {o0} >> >>" }, { text: [{ at: [72, 100], words: "Berths" }] }], {
  objects: [stream("/Type /XObject /Subtype /Image /Width 8 /Height 8 /ColorSpace /DeviceGray /BitsPerComponent 8", "a".repeat(64))],
});

test("a property that is named by the words goes as a whole, in the file's list and in its metadata, and others stay", async () => {
  const xml = (keys: string): string => stream("/Type /Metadata /Subtype /XML", `<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF><rdf:Description><dc:title>Berths</dc:title><pdfx:Company>Slipway</pdfx:Company>${keys}</rdf:Description></rdf:RDF></x:xmpmeta>`);
  const objects = [xml("<pdfx:Karl\xe2\x86\x820020Wren>open</pdfx:Karl\xe2\x86\x820020Wren>")];
  const file = pdf([{ text: [{ at: [72, 100], words: "The boat of Karl Wren" }] }], { catalog: "/Metadata {o0}", objects, info: "/Karl#20Wren (open) /Company (Slipway)" });
  const r = await changed(file, [{ blackOut: "Karl Wren" }]);
  expect([/Karl|Wren/u.test(everything(r.file)), everything(r.file).includes("(Slipway)"), r.notes.map((n) => n.code)]).toEqual([false, true, ["properties_out"]]);
  for (const named of ["pdfx:Karl_x0020_Wren", "Karl-Wren", "xmp:KarlWren"]) {
    const other = pdf([{ text: [{ at: [72, 100], words: "The boat of Karl Wren" }] }], { catalog: "/Metadata {o0}", objects: [xml(`<${named}>open</${named}>`)] });
    expect([named, /Karl|Wren/u.test(everything((await changed(other, [{ blackOut: "Karl Wren" }])).file))]).toEqual([named, false]);
  }
});

test("the file lists nothing about what went from which somebody could try out the words", async () => {
  const drawn = "3f2504e0-4f89-41d3-9a0c-0305e82c3301";
  const digest = (name: string): string => createHash("sha256").update(name).digest("hex").slice(-12);
  const note = (name: string, k: number) => ({ box: [400, 90 + 40 * k, 20, 20] as const, keys: `/Subtype /Text /Contents (Ask Karl Wren) /NM (${name}) /F 4` });
  const names = [drawn, "Karl Wren", "20449173", `${drawn}-Karl Wren`, createHash("md5").update("Karl Wren").digest("hex"), "3f2504e0-4f89-31d3-9a0c-0305e82c3301"];
  const file = pdf([{ text: [{ at: [72, 100], words: "Karl Wren, 20449173" }], on: names.map(note) }], { info: "/Subject (Karl Wren) /Client (Karl Wren)" });
  const list = /\/AOBlacked \[([^\]]*)\]/u.exec(everything((await changed(file, [{ blackOut: "Karl Wren" }])).file))?.[1] ?? "";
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
  expect(await code({ blackOut: ["Karl Wren", 7] })).toEqual([[0, "box_unread", undefined]]);
});

test("a name goes from the choices of a list, the subject and the rich text of a mark and the address of a link", async () => {
  const file = pdf([{ text: [{ at: [72, 100], words: "Owner" }], on: [
    { box: [120, 88, 200, 16], keys: "/Subtype /Widget /FT /Ch /Ff 131072 /T (owner) /F 4 /DA (/Helv 0 Tf 0 g) /Opt [(LiWei) (Ida Quill)]" },
    { box: [400, 90, 20, 20], keys: "/Subtype /Text /Contents (Li Wei) /Subj (To LiWei) /RC (<p>L\\355 Wei</p>) /F 4" },
    { box: [72, 300, 90, 12], keys: "/Subtype /Link /A << /S /URI /URI (https://club.example/liwei) >>" },
  ] }]);
  const r = await changed(file, [{ blackOut: "Li Wei" }]);
  expect([/wei/iu.test(everything(r.file)), part(await reading(r.file), "fields").map((f) => f.choices.map((c) => c.value))]).toEqual([false, [["Ida Quill"]]]);
});

test("a name that a page's end parts goes from both pages, above the page's foot, past a picture and in a cell, and nothing else", async () => {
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
});

test("where what is left of a line would say the name anew it goes too, and the letters beside it are told", async () => {
  const r = await changed(inScript(["\uae40\uc9c0 \uc9c0\uc218 \uc218\uc544"]), [{ blackOut: "\uc9c0\uc218" }]);
  expect([(await texts(r.file)).join(" "), r.notes.filter((n) => n.code === "letters_beside").map((n) => [n.line, /\d+ letters/u.exec(n.said)?.[0]])]).toEqual(["\uae40 \uc544", [["p1", "2 letters"]]]);
});

test("a letter that is drawn in pieces, another letter between them, is read once and goes whole", async () => {
  // As word processors print Thai: the mark says \u0e1c\u0e39\u0e49 for two pieces, and the next letter begins before the second.
  const at = (x: number, y: number, code: string): string => `BT /F9 11 Tf ${x} ${y} Td <${code}> Tj ET`;
  const drawn = `/Span << /ActualText <feff0e1c0e390e49> >> BDC ${at(72, 742, "21")} ${at(78.3, 740.7, "22")} EMC ${at(78.2, 742, "23")} ${at(82.4, 742, "24")}`;
  const file = pdf([{ drawn, keys: "/Resources << /Font << /F9 {o1} >> >>" }], { objects: lettered([["21", "0e1c0e39"], ["22", "0e49"], ["23", "0e40"], ["24", "0e2d"]], [560, 0, 380, 580]) });
  const word = "\u0e1c\u0e39\u0e49\u0e40\u0e2d";
  expect(await texts(file)).toEqual([word]);
  const r = await changed(file, [{ blackOut: word }]);
  expect([await texts(r.file), /<2[1-4]> Tj/u.test(everything(r.file))]).toEqual([[], false]);
});

test("a word that was asked for as one does not take ordinary words with its letters, on a page or in a mark, and what stays is told", async () => {
  const note = (words: string): { box: [number, number, number, number]; keys: string } => ({ box: [400, 90, 20, 20], keys: `/Subtype /Text /Contents (${words}) /F 4` });
  const file = pdf([{ text: [{ at: [72, 100], words: "Ina lives in a house, and I NA as well" }], on: [note("Put it in a box"), note("The Inas")] }]);
  const r = await changed(file, [{ blackOut: "Ina" }]);
  expect([(await texts(r.file)).join(" "), part(await reading(r.file), "marks").map((m) => m.words), r.notes.map((n) => [n.code, n.line])]).toEqual(["lives in a house, and as well", ["Put it in a box", "The Inas"], [["ordinary_words", "p1"], ["ordinary_words", null], ["other_spelling", "p1"]]]);
  expect((await changed(pdf([{ text: [{ at: [72, 100], words: "Karl signs" }], on: [note("The Karls")] }]), [{ blackOut: "Karl" }])).notes.map((n) => [n.code, n.line])).toEqual([["longer_words", null]]);
});

test("a name goes from a line that is drawn twice, as a shadow is, or letter by letter, and on a slanted line the letters beside it stay", async () => {
  const line = (d: number): string => `BT /F1 11 Tf ${72 + d} ${742 - d} Td (Paid by Karl Wren today) Tj ET`;
  expect((await texts((await changed(pdf([{ drawn: `0.6 g ${line(0.3)} 0 g ${line(0)}` }]), [{ blackOut: "Karl Wren" }])).file)).join("")).not.toMatch(/[KW]/u);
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

test("a file that has the words where nothing takes them out is not given back: a pattern, a button's state, a field's name, a photograph's remarks", async () => {
  const text = [{ at: [72, 100] as const, words: "Paid by Karl Wren" }];
  const image = "/Resources << /XObject << /Im0 {o0} >> /Font << /F1 3 0 R >> >>";
  const photo = (filter: string, data: string): Uint8Array => pdf([{ text, drawn: `q 80 0 0 80 100 ${842 - 280} cm /Im0 Do Q`, keys: image }], { objects: [stream(`/Type /XObject /Subtype /Image /Width 8 /Height 8 /ColorSpace /DeviceGray /BitsPerComponent 8 /Filter ${filter}`, data)] });
  const tile = stream("/Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 100 30] /XStep 100 /YStep 30 /Resources << /Font << /F1 3 0 R >> >>", "BT /F1 10 Tf 5 10 Td [(Kar) 20 (l Wren)] TJ ET");
  const files = {
    pattern: pdf([{ text, drawn: "/Pattern cs /P1 scn 0 G 0 0 595 600 re f 0 g", keys: "/Resources << /Font << /F1 3 0 R >> /Pattern << /P1 {o0} >> >>" }], { objects: [tile] }),
    state: pdf([{ text, on: [{ box: [72, 120, 12, 12], keys: "/Subtype /Widget /FT /Btn /T (payer) /V /Off /AS /Off /F 4 /AP << /N << /KarlWren {o0} /Off {o1} >> >>" }] }], { objects: BOX_LOOKS }),
    name: pdf([{ text, on: [{ box: [300, 300, 90, 14], keys: "/Subtype /Widget /FT /Tx /T (Wren) /Parent {o0} /F 4" }] }], { objects: ["<< /T (Karl) /Kids [{m0}] >>"], catalog: "/AcroForm << /Fields [{o0}] >>" }),
    photo: photo("/DCTDecode", "\xff\xd8\xff\xfe\0\x18Taken by K\xe1rl Wren \xff\xd9"),
  };
  for (const [name, file] of Object.entries(files)) expect([name, (await refused(file, [{ blackOut: "Karl Wren" }]))[0]?.code]).toEqual([name, "not_provable"]);
  // A word that the format has for itself is none of these.
  expect((await texts((await changed(pdf([{ text: [{ at: [72, 100], words: "Page Title Font Image" }] }]), [{ blackOut: "Font" }])).file)).join(" ")).toBe("Page Title Image");
});

test("what cannot be found, searched or placed is refused with why", async () => {
  const code = async (edit: unknown, file = FILE): Promise<string | undefined> => (await refused(file, [edit as PdfEdit]))[0]?.code;
  expect(await code({ blackOut: "Ann Teal of the club" })).toBe("words_not_found");
  expect(await code({ blackOut: "north berth", page: 2 })).toBe("words_not_found");
  expect(await code({ blackOut: [[700, 10, 20, 20]], page: 1 })).toBe("place_outside");
  expect(await code({ blackOut: [[10, 10, 20, 20]] })).toBe("edit_unread");
  expect(await code({ blackOut: " " })).toBe("text_empty");
  expect(await code({ blackOut: "Ida Quill" }, SCAN)).toBe("page_unsearched");
});
