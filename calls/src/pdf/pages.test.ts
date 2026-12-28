// The pages of a PDF put in another order, turned, taken out, brought in from another file or added blank, and lines that
// run over many of them.
import { expect, test } from "vitest";
import { changed, latin1, part, reading, refused, said } from "./testing/calls.ts";
import { comparePdf } from "./between.ts";
import { pairPages, type Face } from "./same-pages.ts";
import { BOX_LOOKS, pdf, textField } from "./testing/pdf.ts";

const page = (words: string, ...more: Parameters<typeof pdf>[0]): Parameters<typeof pdf>[0] => [{ text: [{ at: [72, 100], words }] }, ...more];
const FILE = pdf([
  { text: [{ at: [72, 100], words: "The first berth is let." }] },
  { text: [{ at: [72, 100], words: "The second berth is free." }], on: [{ box: [72, 200, 200, 16], keys: textField("boat.name", "Heron") }] },
  { text: [{ at: [72, 100], words: "The third berth is kept." }], on: [{ box: [300, 90, 20, 20], keys: "/Subtype /Text /Contents (Until May) /NM (n-1) /T (Karl Wren)" }] },
]);
const OTHER = pdf(page("A map of the club."), {});
const firstWords = async (file: Uint8Array): Promise<string[]> => {
  const r = await reading(file);
  return part(r, "pages").map((p) => part(r, "words").find((w) => w.page === p.page)?.text ?? "");
};
const kinds = (r: Awaited<ReturnType<typeof changed>>): unknown[] => r.changes.map((c) => [c.kind, c.part, c.page, c.edit]);

test("a page put elsewhere is one change, and the pages it passes are none", async () => {
  const r = await changed(FILE, [{ pages: [3, 1, 2] }]);
  expect(await firstWords(r.file)).toEqual(["The third berth is kept.", "The first berth is let.", "The second berth is free."]);
  expect(r.changes).toMatchObject([{ kind: "moved", part: "pages", line: "p1", page: 1, from: { page: 3 }, edit: 0 }]);
  expect(part(await reading(r.file), "marks")).toMatchObject([{ page: 1, words: "Until May", author: "Karl Wren" }]);
});

test("a page taken out is gone from the file with its fields, and each of them is told", async () => {
  for (const edit of [{ remove: "p2" }, { pages: [1, 3] }]) {
    const r = await changed(FILE, [edit]);
    expect(kinds(r)).toEqual([["removed", "pages", 2, 0], ["removed", "fields", 2, 0]]);
    expect(r.written).toBe("whole");
    expect(latin1(r.file)).not.toMatch(/Heron|second/u);
    expect(await firstWords(r.file)).toEqual(["The first berth is let.", "The third berth is kept."]);
  }
});

test("a page turned is one change, and what lies on it is where it was", async () => {
  const r = await changed(FILE, [{ pages: [1, 2, { page: 3, turn: 90 }] }]);
  expect(r.changes).toMatchObject([{ kind: "format", part: "pages", page: 3, was: expect.stringContaining("portrait"), now: expect.stringContaining("landscape") }]);
  expect(part(await reading(r.file), "pages")[2]).toMatchObject({ turn: 90, width: 842, height: 595 });
});

test("a turned page whose heading and lines are read in another order has no other words", async () => {
  const file = pdf([{ text: [{ at: [72, 90], words: "Mooring licence", size: 20 }, { at: [72, 130], words: "Boat" }, { at: [72, 170], words: "Owner of the boat" }, { at: [72, 210], words: "Berth" }] }]);
  const r = await changed(file, [{ pages: [{ page: 1, turn: 90 }] }]);
  expect(kinds(r)).toEqual([["format", "pages", 1, 0]]);
});

test("pages that print the same are the ones in their places where a program gave them other numbers", () => {
  const blank = (...keys: readonly string[]): Face[] => keys.map((key) => ({ key, print: "blank", words: [] }));
  const { was, moved } = pairPages(blank("6 0", "8 0", "10 0"), blank("8 0", "10 0", "12 0"));
  expect([was, moved.size]).toEqual([[0, 1, 2], 0]);
  expect(pairPages(blank("6 0", "8 0", "10 0"), blank("10 0", "6 0", "8 0")).was).toEqual([2, 0, 1]);
});

test("pages come from another file, and blank ones of the size beside them or their own", async () => {
  const r = await changed(FILE, [{ pages: [1, { from: OTHER }, { blank: true }, { blank: true, width: 300, height: 200 }, 2, 3, { from: FILE, page: 2 }] }]);
  const pages = part(await reading(r.file), "pages");
  expect(pages.map((p) => [p.width, p.height, p.holds])).toEqual([[595, 842, "words"], [595, 842, "words"], [595, 842, "nothing"], [300, 200, "nothing"], ...Array<unknown>(3).fill([595, 842, "words"])]);
  expect(r.changes.filter((c) => c.part === "pages").map((c) => [c.kind, c.page])).toEqual([2, 3, 4, 7].map((n) => ["added", n]));
  expect(r.changes.find((c) => c.part === "fields")).toMatchObject({ kind: "added", field: "boat.name 2", edit: 0 });
  expect(r.notes.map((n) => n.code)).toEqual(["field_renamed"]);
});

test("fields and marks are changed on the pages as they were given, whatever becomes of the pages", async () => {
  const r = await changed(FILE, [{ field: "boat.name", value: "Curlew" }, { pages: [2, 1] }, { page: 1, at: [100, 300], text: "Paid" }]);
  const after = await reading(r.file);
  expect(part(after, "fields")).toMatchObject([{ value: "Curlew", page: 1 }]);
  expect(part(after, "marks")).toMatchObject([{ words: "Paid", page: 2 }]);
  expect(new Set(r.changes.map((c) => c.edit))).toEqual(new Set([0, 1, 2]));
  expect(latin1(r.file)).not.toMatch(/Heron/u);
});

test("a typeface whose name has a blank in it, which the format does not allow, is still there after the file is written whole", async () => {
  const file = pdf(page("The first berth is let.", { text: [{ at: [72, 100], words: "The second berth is free." }], keys: "/Resources << /Font << /F1 {o0} >> >>" }), {
    objects: ["<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica Neue /Encoding /WinAnsiEncoding >>"],
  });
  expect(await firstWords((await changed(file, [{ pages: [2, 1] }])).file)).toEqual(["The second berth is free.", "The first berth is let."]);
  expect(latin1((await changed(file, [{ pages: [2] }])).file)).toMatch(/\/Subtype \/Type1\s*\/BaseFont \/Helvetica\s*\/Encoding/u);
});

test("the pages as they are change nothing, and a list that cannot be is refused with why", async () => {
  expect((await changed(FILE, [{ pages: [1, 2, 3] }])).written).toBe("as_given");
  const code = async (...edits: Parameters<typeof changed>[1]): Promise<string | undefined> => (await refused(FILE, edits))[0]?.code;
  expect(await code({ pages: [1, 4] })).toBe("page_not_found");
  expect(await code({ pages: [1, 1] })).toBe("page_twice");
  expect(await code({ pages: [] })).toBe("pages_empty");
  expect(await code({ remove: "p1" }, { remove: "p2" }, { remove: "p3" })).toBe("pages_empty");
  expect(await code({ remove: "p9" })).toBe("line_not_found");
  expect(await code({ pages: [{ from: new Uint8Array([1, 2]) }] })).toBe("source_unreadable");
  expect(await code({ pages: [1, 2] }, { remove: "p2" }, { remove: "p1" })).toBe("edits_overlap");
});

test("a line that runs over pages is put on them, worded otherwise and taken off", async () => {
  const on = await changed(FILE, [{ running: "Page 1", pages: [1, 2, 3], at: "bottom centre", numbered: true }]);
  expect(said(on.changes)).toEqual([{ kind: "added", was: null, now: "stamp on all pages, bottom centre, 10 pt, numbered: Page 1", edit: 0 }]);
  const [line] = part(await reading(on.file), "running");
  const again = await changed(on.file, [{ line: "r1", text: line?.text.replace("Page 1", "Sheet 1") ?? "" }]);
  expect(said(again.changes)).toMatchObject([{ kind: "text", edit: 0, now: expect.stringContaining("Sheet 1") }]);
  const off = await changed(again.file, [{ remove: "r1" }]);
  expect(off.changes).toMatchObject([{ kind: "removed", part: "running", edit: 0 }]);
  expect(part(await reading(off.file), "running")).toEqual([]);
  expect((await refused(FILE, [{ running: "Strona \u0142", pages: [1], at: "centre" }]))[0]?.code).toBe("letters_missing");
});

test("a page that goes takes its number with it", async () => {
  const on = await changed(FILE, [{ running: "Page 1", pages: [1, 2, 3], at: "bottom centre", numbered: true }]);
  const r = await changed(on.file, [{ remove: "p1" }]);
  expect(said(r.changes).slice(1)).toMatchObject([{ kind: "text", was: expect.stringContaining("Page 1"), now: expect.stringContaining("Page 2"), followed: true }]);
});

test("an edit that is half of one, or two in one, is refused, and never read as a shorter one", async () => {
  const code = async (edit: unknown): Promise<string | undefined> => (await refused(FILE, [edit as never]))[0]?.code;
  expect(await code({ running: undefined, pages: [1], at: "centre" })).toBe("text_empty");
  expect(await code({ pages: [1], at: "centre" })).toBe("edit_unread");
  expect(await code({ pages: [1], remove: "p2" })).toBe("edit_unread");
  expect(await code({ pages: [{ page: 2, blank: true }] })).toBe("edit_unread");
});

test("a running line that the pages have already is not printed twice", async () => {
  const run = { running: "Page 1", pages: [1, 2, 3], at: "bottom centre", numbered: true } as const;
  const on = await changed(FILE, [run, run]);
  expect(on.changes).toHaveLength(1);
  expect((await changed(on.file, [run])).written).toBe("as_given");
});

test("two files that say the same under other object numbers have no change between them", async () => {
  const notes = [{ box: [300, 90, 20, 20], keys: "/Subtype /Text /Contents (Until May) /F 4" }, { box: [300, 390, 20, 20], keys: "/Subtype /Text /Contents (Which berth?) /F 4" }] as const;
  const [one, other] = [notes, notes.toReversed()].map((on) => pdf([{ text: [{ at: [72, 100], words: "The first berth is let." }], on }]));
  const r = await comparePdf(one ?? FILE, other ?? FILE);
  expect(r.ok && r.changes).toEqual([]);
});

test("a choice whose button goes with its page is chosen no more, and can be made anew", async () => {
  const button = (state: string): string => `/Subtype /Widget /Parent {o0} /AS /Off /F 4 /AP << /N << /${state} {o1} /Off {o2} >> >>`;
  const file = pdf(["north", "south", "east"].map((name) => ({ text: [{ at: [72, 100] as const, words: `The ${name} berth` }], on: [{ box: [72, 200, 12, 12] as const, keys: button(name) }] })), {
    catalog: "/AcroForm << /Fields [{o0}] >>",
    objects: ["<< /FT /Btn /Ff 49152 /T (berth) /V /north /Kids [{m0} {m1} {m2}] >>", ...BOX_LOOKS],
  });
  const r = await changed(file, [{ remove: "p1" }]);
  expect(part(await reading(r.file), "fields")).toMatchObject([{ value: null, fixed: null }]);
  expect(part(await reading((await changed(r.file, [{ field: "berth", value: "south" }])).file), "fields")[0]?.value).toBe("south");
});

test("a page that is turned keeps the running line printed on it, which is no change", async () => {
  const on = await changed(FILE, [{ running: "Page 1", pages: [1, 2, 3], at: "bottom centre", numbered: true }]);
  const r = await changed(on.file, [{ pages: [1, 2, { page: 3, turn: 90 }] }]);
  expect(r.changes.filter((c) => c.kind === "removed" || c.kind === "added")).toEqual([]);
});
