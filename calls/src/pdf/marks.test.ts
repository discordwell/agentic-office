// Marks put on a PDF's pages where a person clicked or dragged, changed, moved, taken off and put back.
import { expect, test } from "vitest";
import { deflateSync } from "node:zlib";
import type { PdfEdit, PdfMark } from "../index.ts";
import { changed, latin1, part, reading, refused } from "./testing/calls.ts";
import { pdf } from "./testing/pdf.ts";

const PAGE = pdf([
  {
    text: [
      { at: [72, 80], words: "Mooring licence", size: 20 },
      { at: [72, 120], words: "A boat is booked two days before." },
      { at: [72, 134], words: "Life jackets are worn, two days or ten." },
      { at: [90, 230], words: "Insured" },
    ],
    drawn: "0.8 w 72 612 12 12 re S",
  },
  { keys: "/Rotate 90", text: [{ at: [72, 80], words: "The slip is shut in May." }] },
]);

const marks = async (file: Uint8Array): Promise<PdfMark[]> => part(await reading(file), "marks");
async function put(edit: PdfEdit, file: Uint8Array = PAGE): Promise<{ readonly mark: PdfMark; readonly file: Uint8Array }> {
  const r = await changed(file, [edit]);
  expect(r.changes).toHaveLength(1);
  expect(r.changes[0]).toMatchObject({ kind: "added", part: "marks", was: null, edit: 0 });
  const mark = (await marks(r.file)).find((m) => m.line === r.changes[0]?.line);
  if (mark === undefined) throw new Error("no mark");
  return { mark, file: r.file };
}
const near = (box: readonly number[], to: readonly number[], by = 1): void => box.forEach((v, i) => expect(Math.abs(v - (to[i] ?? 0))).toBeLessThanOrEqual(by));

test("a note stands where it is put, under its author's name and day, and the bytes given stay in front", async () => {
  const { mark, file } = await put({ mark: "note", page: 1, at: [300, 200], words: "Which berth?" });
  expect(mark).toMatchObject({ kind: "note", author: "Ann Teal", date: "2027-03-02T09:00:00Z", words: "Which berth?", page: 1, box: [300, 200, 20, 20] });
  expect(file.slice(0, PAGE.length)).toEqual(PAGE);
});

test("the page's words are marked by what they say, the nth time they stand there, or by boxes", async () => {
  const { mark } = await put({ mark: "highlight", page: 1, on: "two days", nth: 2, words: "Three?" });
  expect(mark).toMatchObject({ kind: "highlight", on: "two days", words: "Three?" });
  expect(mark.boxes[0]?.[1]).toBeGreaterThan(120);
  const dragged = await put({ mark: "strikeout", page: 1, on: [[72, 110, 60, 12]], colour: "#0000ff" });
  expect(dragged.mark).toMatchObject({ kind: "strikeout", colour: "#0000ff", boxes: [[72, 110, 60, 12]], words: "" });
  expect((await refused(PAGE, [{ mark: "highlight", page: 1, on: "two days" }]))[0]).toMatchObject({ edit: 0, code: "words_ambiguous" });
  expect((await refused(PAGE, [{ mark: "highlight", page: 1, on: "ten days" }]))[0]).toMatchObject({ code: "words_not_found" });
});

test("words go where a person clicked, in the size of the page's words, and are drawn in the file", async () => {
  const { mark } = await put({ page: 1, at: [300, 116], text: "4 May 2027" });
  expect(mark).toMatchObject({ kind: "words", words: "4 May 2027", colour: "#000000" });
  // The page's words are 11 points large: one line is a little over 13 high.
  near(mark.box, [298, 108, 60, 17], 4);
  const wide = await put({ page: 1, at: [300, 300], text: "The slip is shut in May and the crane is away", width: 100, size: 12 });
  expect(wide.mark.box[2]).toBeCloseTo(104, 0);
  expect(wide.mark.box[3]).toBeGreaterThan(40);
});

test("a tick fits the printed box round the click, and stands at the click where there is none", async () => {
  // The box is drawn 72 points from the left and 842 - 624 = 218 from the top.
  const { mark } = await put({ page: 1, at: [75, 227], tick: "cross" });
  expect(mark).toMatchObject({ kind: "tick", words: "\u2717" });
  near(mark.box, [72.6, 218.6, 10.8, 10.8], 2);
  near((await put({ page: 1, at: [400, 400], tick: "tick", size: 20 })).mark.box, [390, 390, 20, 20]);
});

/** A PNG of 4 by 2 pixels, half of them clear. */
function png(): Uint8Array {
  const chunk = (type: string, data: Uint8Array): Buffer => {
    const body = Buffer.concat([Buffer.from(type, "latin1"), data]);
    let crc = 0xffffffff;
    for (const b of body) {
      crc ^= b;
      for (let k = 0; k < 8; k++) crc = crc & 1 ? (crc >>> 1) ^ 0xedb88320 : crc >>> 1;
    }
    const [length, sum] = [Buffer.alloc(4), Buffer.alloc(4)];
    length.writeUInt32BE(data.length);
    sum.writeUInt32BE((crc ^ 0xffffffff) >>> 0);
    return Buffer.concat([length, body, sum]);
  };
  const row = [0, ...[0, 1, 2, 3].flatMap((x) => [0, 0, 120, x % 2 === 0 ? 255 : 0])];
  return new Uint8Array(
    Buffer.concat([
      Buffer.from("89504e470d0a1a0a", "hex"),
      chunk("IHDR", Uint8Array.from([0, 0, 0, 4, 0, 0, 0, 2, 8, 6, 0, 0, 0])),
      chunk("IDAT", deflateSync(Uint8Array.from([...row, ...row]))),
      chunk("IEND", new Uint8Array()),
    ]),
  );
}

test("a picture keeps its shape, and what is clear in it stays clear", async () => {
  const { mark, file } = await put({ page: 1, at: [320, 640], picture: png(), width: 140 });
  expect(mark).toMatchObject({ kind: "picture", box: [320, 640, 140, 70] });
  expect(latin1(file)).toContain("/SMask");
  expect((await refused(PAGE, [{ page: 1, at: [320, 640], picture: new Uint8Array([1, 2, 3]), width: 140 }]))[0]).toMatchObject({ code: "picture_unread" });
});

test("a mark on a turned page stands where the page is shown, upright", async () => {
  const { mark } = await put({ page: 2, at: [500, 300], text: "Shut", size: 12 });
  near(mark.box, [498, 291, 30, 18], 4);
});

test("a mark is worded otherwise, coloured, moved and made larger, whoever put it there", async () => {
  const stamped = await put({ mark: "stamp", page: 1, at: [300, 60], words: "PAID" });
  const { line, box } = stamped.mark;
  const r = await changed(stamped.file, [{ line, box: [100, 500, box[2] * 2, box[3] * 2], page: 1 }], { author: "Karl Wren" });
  expect(r.changes).toMatchObject([{ kind: "moved", line, edit: 0, from: { page: 1, box } }]);
  const [moved] = await marks(r.file);
  near(moved?.box ?? [], [100, 500, box[2] * 2, box[3] * 2]);
  const s = await changed(r.file, [{ line, words: "NOT PAID" }, { line, colour: "#008000" }]);
  expect(s.changes).toHaveLength(1);
  expect(s.notes).toEqual([]);
  expect((await marks(s.file))[0]).toMatchObject({ words: "NOT PAID", colour: "#008000", author: "Ann Teal" });
  expect(latin1(s.file)).not.toContain("(PAID)");
});

test("a mark goes with the answers to it, and nothing of its words stays in the file", async () => {
  const note = await put({ mark: "note", page: 1, at: [300, 200], words: "Which berth?" });
  const r = await changed(note.file, [{ answer: note.mark.line, words: "The north one." }]);
  const answer = (await marks(r.file)).find((m) => m.answers === note.mark.line);
  expect([answer?.words, r.changes[0]?.edit]).toEqual(["The north one.", 0]);
  const gone = await changed(r.file, [{ remove: note.mark.line }]);
  expect(gone.changes.map((c) => [c.kind, c.line, c.edit]).sort()).toEqual([["removed", note.mark.line, 0], ["removed", answer?.line, undefined]].sort());
  expect([gone.written, await marks(gone.file)]).toEqual(["whole", []]);
  expect(latin1(gone.file)).not.toContain("Which berth?");
});

test("a mark that was taken off, moved or worded otherwise is put back as it was", async () => {
  const words = await put({ page: 1, at: [300, 116], text: "4 May 2027" });
  const [had] = await marks(words.file);
  const line = words.mark.line;
  for (const edit of [{ remove: line }, { line, box: [20, 20, 90, 17] }, { line, words: "5 May" }] satisfies PdfEdit[]) {
    const other = await changed(words.file, [edit]);
    const back = await changed(other.file, [{ back: line, from: words.file }]);
    expect(back.changes).toHaveLength(1);
    expect((await marks(back.file))[0]).toEqual({ ...had, line: expect.any(String) });
  }
});

test("marks on several pages, words and a field's value go in one call, each change with its edit", async () => {
  const r = await changed(PAGE, [
    { mark: "underline", page: 2, on: "in May" },
    { page: 1, at: [300, 116], text: "4 May 2027" },
    { mark: "note", page: 2, at: [100, 100], words: "Since when?" },
  ]);
  expect(r.changes.map((c) => [c.page, c.edit]).sort()).toEqual([[1, 1], [2, 0], [2, 2]]);
});

test("a place that is on no page, a colour that is none and a mark that is not there are refused with why", async () => {
  const code = async (edit: PdfEdit): Promise<string | undefined> => (await refused(PAGE, [edit]))[0]?.code;
  expect(await code({ mark: "note", page: 3, at: [1, 1], words: "?" })).toBe("page_not_found");
  expect(await code({ page: 1, at: [700, 20], text: "?" })).toBe("place_outside");
  expect(await code({ page: 1, at: [70, 20], text: "?", colour: "red" })).toBe("colour_unread");
  expect(await code({ line: "m99", words: "?" })).toBe("line_not_found");
  expect(await code({ page: 1, at: [70, 20], text: " " })).toBe("text_empty");
});

test("words with letters that no typeface at hand has are refused, and letters written in another way are drawn", async () => {
  for (const edit of [{ page: 1, at: [100, 300], text: "Paid \u2605" }, { mark: "stamp", page: 1, at: [100, 300], words: "\u05e9\u05d5\u05dc\u05dd" }] as const)
    expect((await refused(PAGE, [edit]))[0]).toMatchObject({ edit: 0, code: "letters_missing" });
  const r = await changed(PAGE, [{ page: 1, at: [100, 300], text: "Cafe\u0301 \ufb01ne\u00a0day" }]);
  expect(latin1(r.file)).toContain("(Caf\\351 fine day)");
});

test("words put with a width keep it when they are coloured or worded otherwise", async () => {
  const put = await changed(PAGE, [{ page: 1, at: [100, 300], text: "The boat stays at the north berth until the end of May", width: 100 }]);
  const [was] = await marks(put.file);
  const line = was?.line ?? "";
  const red = await changed(put.file, [{ line, colour: "#ff0000" }]);
  expect(red.changes).toMatchObject([{ kind: "format", box: was?.box }]);
  const now = (await marks((await changed(put.file, [{ line, words: "The boat stays at the south berth until the end of June" }])).file))[0];
  expect(now?.box).toEqual(was?.box);
});

/** Marks of another program: a text box, centred, with a border, and a note with an answer to it. */
const BOXED = pdf([
  { text: [{ at: [72, 100], words: "The first berth is let." }], on: [
    { box: [100, 200, 160, 50], keys: "/Subtype /FreeText /Contents (Until May) /DA (0 0 1 rg /Helv 12 Tf) /Q 1 /BS << /W 1 >> /NM (box) /F 4", look: "1 0 0 RG 1 w 0.5 0.5 159 49 re S BT 0 0 1 rg /F1 12 Tf 50 30 Td (Until May) Tj ET" },
    { box: [72, 88, 60, 14], keys: "/Subtype /Highlight /QuadPoints [72 754 132 754 72 740 132 740] /C [0.6] /CA 0.3 /NM (grey) /F 4 /Popup {m2}", look: "0.6 g 0 0 60 14 re f" },
    { box: [400, 88, 200, 100], keys: "/Subtype /Popup /Parent {m1}" },
  ] },
  { text: [{ at: [72, 100], words: "The second berth is free." }], keys: "/Rotate 90" },
]);

test("another program's mark that moves or changes its colour keeps the rest of its look", async () => {
  const [box, grey] = await marks(BOXED);
  const r = await changed(BOXED, [{ line: box?.line ?? "", colour: "#00ff00" }]);
  expect(r.changes).toMatchObject([{ kind: "format", box: [100, 200, 160, 50] }]);
  expect(latin1(r.file)).toMatch(/1 0 0 RG[^]*0 1 0 rg \/F1 12 Tf 50 30 Td/u);
  const moved = await changed(BOXED, [{ line: grey?.line ?? "", box: [72, 300, 60, 14] }]);
  expect(latin1(moved.file)).toContain("0.6 g 0 0 60 14 re f");
  const worded = await changed(BOXED, [{ line: box?.line ?? "", words: "Until June" }]);
  expect((await marks(worded.file))[0]?.box).toEqual([100, 200, 160, 50]);
});

test("a picture goes to a page that is turned otherwise, and one that takes no colour is refused alone", async () => {
  const put = await changed(BOXED, [{ page: 1, at: [300, 300], picture: png(), width: 80 }]);
  const picture = (await marks(put.file)).find((m) => m.kind === "picture");
  const there = await changed(put.file, [{ line: picture?.line ?? "", page: 2 }]);
  expect((await marks(there.file)).find((m) => m.kind === "picture")).toMatchObject({ page: 2, box: picture?.box });
  const r = await changed(put.file, [{ line: picture?.line ?? "", colour: "#00ff00" }, { page: 1, at: [100, 600], text: "Paid" }], { allOrNothing: false });
  expect([r.refused.map((x) => [x.edit, x.code]), r.changes.map((c) => c.edit)]).toEqual([[[0, "colour_fixed"]], [1]]);
});

test("a note and its answers are put back in one call or by the note alone, under what lay over them", async () => {
  const first = await changed(PAGE, [{ mark: "note", page: 1, at: [300, 90], words: "Which berth?" }]);
  const note = (await marks(first.file))[0]?.line ?? "";
  const answered = await changed(first.file, [{ answer: note, words: "The north one." }]);
  const over = await changed(answered.file, [{ page: 1, at: [300, 100], text: "Seen" }]);
  const before = await marks(over.file);
  const answer = before.find((m) => m.answers !== null)?.line ?? "";
  const without = await changed(over.file, [{ remove: note }]);
  for (const edits of [[{ back: note, from: over.file }], [{ back: answer, from: over.file }, { back: note, from: over.file }]]) {
    const after = await marks((await changed(without.file, edits)).file);
    expect(after.map((m) => [m.words, m.answers === null])).toEqual(before.map((m) => [m.words, m.answers === null]));
  }
});

test("a mark put back is never taken for another one of its name", async () => {
  const copies = pdf([1, 2].map((n) => ({ text: [{ at: [72, 100] as const, words: `Page ${n}` }], on: [{ box: [300, 90, 20, 20] as const, keys: `/Subtype /Text /Contents (On ${n}) /NM (same) /F 4` }] })));
  const [first] = await marks(copies);
  const without = await changed(copies, [{ remove: first?.line ?? "" }]);
  const back = await changed(without.file, [{ back: first?.line ?? "", from: copies }]);
  expect((await marks(back.file)).map((m) => [m.page, m.words])).toEqual([[1, "On 1"], [2, "On 2"]]);
});

test("nothing of a mark taken off stays in a file whose structure names it", async () => {
  const tagged = pdf([{ text: [{ at: [72, 100], words: "The first berth is let." }], on: [{ box: [300, 90, 20, 20], keys: "/Subtype /Text /Contents (Until May) /StructParent 0 /F 4" }] }], {
    catalog: "/MarkInfo << /Marked true >> /StructTreeRoot {o0}",
    objects: ["<< /Type /StructTreeRoot /K {o1} >>", "<< /Type /StructElem /S /Annot /P {o0} /Pg {p0} /K << /Type /OBJR /Obj {m0} >> >>"],
  });
  const r = await changed(tagged, [{ remove: (await marks(tagged))[0]?.line ?? "" }]);
  expect([r.written, latin1(r.file).includes("Until May")]).toEqual(["whole", false]);
});

test("places off the page, a repeat the page does not have and edits that contradict each other are refused", async () => {
  const [box] = await marks(BOXED);
  const line = box?.line ?? "";
  const code = async (...edits: Parameters<typeof refused>[1]): Promise<string | undefined> => (await refused(BOXED, edits))[0]?.code;
  expect(await code({ page: 0, at: [1, 1], text: "a" })).toBe("page_not_found");
  expect(await code({ line, box: [-500, -500, 20, 20] })).toBe("place_outside");
  expect(await code({ line, box: [1, 1, 0, 0] })).toBe("box_unread");
  expect(await code({ mark: "highlight", page: 1, on: "first", nth: 9 })).toBe("words_not_found");
  expect(await code({ remove: line }, { answer: line, words: "No" })).toBe("edits_overlap");
  expect(await code({ remove: line }, { line, words: "No" })).toBe("edits_overlap");
});

test("words that go past the page's edge say so", async () => {
  const r = await changed(PAGE, [{ page: 1, at: [100, 838], text: "Paid\nin full" }]);
  expect(r.notes).toMatchObject([{ code: "past_edge", line: r.changes[0]?.line }]);
});

test("words are marked where they stand on a page that is read upside down or from its side", async () => {
  const at = (m: string): Uint8Array => pdf([{ drawn: `BT /F1 11 Tf ${m} 300 400 Tm (Pay in two days or before) Tj ET` }]);
  const placed = async (m: string): Promise<readonly number[]> => (await marks((await changed(at(m), [{ mark: "highlight", page: 1, on: "two days" }])).file))[0]?.box.map(Math.round) ?? [];
  expect(await placed("-1 0 0 -1")).toEqual([223, 440, 43, 10]);
  const [, top = 0, , high = 0] = await placed("0 1 -1 0");
  expect([top > 355 && top < 372, high > 35 && high < 55]).toEqual([true, true]);
});
