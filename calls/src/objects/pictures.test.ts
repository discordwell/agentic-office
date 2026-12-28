// Pictures as a program reads and changes them: a new one, another size, another file, a move, and what is refused.
import { expect, test } from "vitest";
import { changed, decided, linesOf, named, pendingIn, refused, said, texts } from "../testing/calls.ts";
import { media, png, tiff } from "../testing/pictures.ts";
import { commented, para, partOf, run, table, word } from "../testing/word.ts";
import type { Edit, Picture } from "../types.ts";

/** A drawing in the line of 20 × 10 pt, named by its number. */
const DRAWN = (n: number): string =>
  `<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="254000" cy="127000"/><wp:docPr id="${n}" name="Mark ${n}"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"/></a:graphic></wp:inline></w:drawing></w:r>`;
const LINES = ["The quay is mended.", "The crane stands.", "Boats pay by length.", "The gate is shut."];
const PLAIN = word(LINES.map((t) => para(run(t))).join(""));
const picturesIn = async (file: Uint8Array): Promise<Picture[]> => (await linesOf(file)).flatMap((l) => l.pictures);
const only = async (file: Uint8Array): Promise<Picture> => {
  const [one, ...more] = await picturesIn(file);
  if (one === undefined || more.length > 0) throw new Error(`${more.length + 1} pictures`);
  return one;
};
const added = async (file: Uint8Array, after: string, picture: Extract<Edit, { after: string; picture: object }>["picture"], more = {}) =>
  changed(file, [{ after: await named(file, after), picture }], more);
/** The plain file with a picture of 200 × 100 pixels, 150 × 75 pt, under its first line. */
const SHOWN = (await added(PLAIN, "quay", { file: png(200, 100), alt: "The quay from the north" })).file;

test("a new picture stands after its line at its own size, with its words, and is the one change", async () => {
  const file = png(200, 100);
  const r = await added(PLAIN, "quay", { file, alt: "The quay from the north" });
  const token = '⟦picture "Picture 1", alt text "The quay from the north"⟧';
  expect(said(r.changes)).toEqual([{ kind: "added", was: null, now: token, edit: 0, followed: undefined }]);
  expect(await texts(r.file)).toEqual([LINES[0], token, ...LINES.slice(1)]);
  expect(await only(r.file)).toEqual({ id: expect.any(String), kind: "picture", alt: "The quay from the north", width: 150, height: 75, floating: false });
  expect([...media(r.file).values()]).toEqual([file]);
});

test("a picture is as wide as asked, and never wider than its column or higher than its page", async () => {
  const small = await only((await added(PLAIN, "quay", { file: png(200, 100), alt: "", width: 300 })).file);
  expect([small.width, small.height]).toEqual([300, 150]);
  const wide = await added(PLAIN, "quay", { file: png(200, 100), alt: "", width: 900 });
  const { width, height } = await only(wide.file);
  // The A4 page's text is 451.3 pt wide between its margins.
  expect([width, height]).toEqual([451.3, 225.7]);
  expect(wide.notes.map((n) => n.code)).toEqual(["picture_fitted"]);
  const tall = await only((await added(PLAIN, "quay", { file: png(300, 3000), alt: "" })).file);
  expect([tall.width, tall.height]).toEqual([69.8, 697.9]);
});

test("new pictures and new lines after one line stand in the order of the edits, also where that line goes", async () => {
  const after = await named(PLAIN, "crane");
  const picture = (alt: string) => ({ after, picture: { file: png(20, 10), alt } });
  const edits = [{ after, text: "One." }, picture("two"), { after, text: "Three." }, picture("four")];
  const middle = ["One.", '⟦picture "Picture 1", alt text "two"⟧', "Three.", '⟦picture "Picture 2", alt text "four"⟧'];
  expect(await texts((await changed(PLAIN, edits)).file)).toEqual([LINES[0], LINES[1], ...middle, LINES[2], LINES[3]]);
  const gone = await changed(PLAIN, [{ remove: after }, ...edits]);
  expect(await texts(gone.file)).toEqual([LINES[0], ...middle, LINES[2], LINES[3]]);
  // Two pictures of the same bytes are one part of the file.
  expect(media(gone.file).size).toBe(1);
});

test("a tracked new picture is an insertion: rejected it leaves the lines given, accepted it stays", async () => {
  const r = await added(PLAIN, "gate", { file: png(20, 10), alt: "A mast" }, { tracked: true });
  expect(r.changes.map((c) => [c.kind, c.edit, c.revisions.length > 0]).at(-1)).toEqual(["added", 0, true]);
  const rejected = await decided(r.file, "reject");
  expect(await texts(rejected)).toEqual(LINES);
  expect(await picturesIn(await decided(r.file, "accept"))).toHaveLength(1);
});

test("one side of a size given, the other follows; nothing else of the file changes, and Word tracks none of it", async () => {
  const { id } = await only(SHOWN);
  const r = await changed(SHOWN, [{ picture: id, width: 300 }], { tracked: true });
  expect(await only(r.file)).toMatchObject({ width: 300, height: 150 });
  expect(r.changes.map(({ kind, what, edit, revisions }) => ({ kind, what, edit, revisions }))).toEqual([
    { kind: "format", what: "picture 150 × 75 pt → 300 × 150 pt", edit: 0, revisions: [] },
  ]);
  expect(r.notes.map((n) => n.code)).toEqual(["not_tracked"]);
  expect(media(r.file)).toEqual(media(SHOWN));
  expect(await only((await changed(SHOWN, [{ picture: id, height: 25 }])).file)).toMatchObject({ width: 50, height: 25 });
  const same = await changed(SHOWN, [{ picture: id, width: 150 }]);
  expect([same.changes, same.notes.map((n) => n.code)]).toEqual([[], ["nothing_to_change"]]);
});

test("another file takes the old one's frame whole, and the old one is no longer in the file", async () => {
  const { id } = await only(SHOWN);
  const tall = png(50, 100, 7);
  const r = await changed(SHOWN, [{ picture: id, file: tall, alt: "The crane" }]);
  expect(await only(r.file)).toMatchObject({ width: 150, height: 75, alt: "The crane" });
  expect(r.changes.map((c) => c.what)).toEqual(["picture → another picture"]);
  expect([...media(r.file).values()]).toEqual([tall]);
  // A quarter as wide as its frame, it has one and a half times its own width free on either side.
  expect(partOf(r.file)).toContain('<a:srcRect l="-150000" t="0" r="-150000" b="0"/>');
  // With a size asked as well, the frame takes its shape.
  expect(await only((await changed(SHOWN, [{ picture: id, file: tall, width: 60 }])).file)).toMatchObject({ width: 60, height: 120 });
});

test("a picture's line taken out and put in elsewhere is moved, and a tracked move can be rejected", async () => {
  const line = (await linesOf(SHOWN)).find((l) => l.pictures.length > 0);
  if (line === undefined) throw new Error("no picture");
  const edits = [{ remove: line.line }, { after: await named(SHOWN, "gate"), text: line.text }];
  const r = await changed(SHOWN, edits);
  expect(said(r.changes)).toEqual([{ kind: "moved", was: line.text, now: line.text, edit: 1, followed: undefined }]);
  expect(r.notes).toEqual([]);
  expect(await texts(r.file)).toEqual([...LINES, line.text]);
  const between = [{ remove: line.line }, { after: await named(SHOWN, "Boats"), text: line.text }];
  const tracked = await changed(SHOWN, between, { tracked: true });
  expect(tracked.changes.map((c) => [c.kind, c.edit])).toEqual([["removed", 0], ["added", 1]]);
  expect(new Set(tracked.changes.map((c) => c.id)).size).toBe(1);
  expect(await texts(await decided(tracked.file, "reject"))).toEqual(await texts(SHOWN));
  expect(await texts(await decided(tracked.file, "accept"))).toEqual([...LINES.slice(0, 3), line.text, LINES[3]]);
});

test("an SVG goes in with a PNG beside it, and a TIFF of one colour at the size its resolution gives", async () => {
  const svg = new TextEncoder().encode('<!DOCTYPE svg PUBLIC "-//W3C//DTD SVG 1.1//EN" "svg11.dtd"><!-- bar --><svg xmlns="http://www.w3.org/2000/svg" width="40" height="20"><rect width="40" height="20"/></svg>');
  const drawn = png(40, 20);
  const r = await added(PLAIN, "quay", { file: svg, png: drawn, alt: "A bar" });
  expect(new Set(media(r.file).values())).toEqual(new Set([drawn, svg]));
  expect(await only((await added(PLAIN, "quay", { file: tiff(720, 360), alt: "" })).file)).toMatchObject({ width: 360, height: 180 });
});

test("an older picture drawn as a rectangle shows and takes its alt text and its size", async () => {
  const older =
    '<w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:rect id="s1" style="width:2in;height:72pt" alt="A buoy"/></w:pict></w:r>';
  const file = word(para(older) + para(run("Under it.")));
  const picture = await only(file);
  expect(picture).toMatchObject({ kind: "drawing", alt: "A buoy", width: 144, height: 72 });
  const r = await changed(file, [{ picture: picture.id, height: 36, alt: "A red buoy" }]);
  expect(await only(r.file)).toMatchObject({ alt: "A red buoy", width: 72, height: 36 });
});

test("what cannot be made is refused by its edit, with what would work", async () => {
  const [after, row] = [await named(PLAIN, "quay"), word(table([["a", "b"], ["c", "d"]]) + para(run("End.")))];
  const { id } = await only(SHOWN);
  const line = (await linesOf(SHOWN)).find((l) => l.pictures.length > 0)?.line ?? "";
  const webp = new TextEncoder().encode("RIFF1234WEBPVP8 ");
  const svg = new TextEncoder().encode("<svg/>");
  const codes = async (file: Uint8Array, edits: readonly unknown[]): Promise<unknown[]> =>
    (await refused(file, edits as Edit[])).refused.map((r) => [r.edit, r.code]);
  const picture = { file: png(20, 10), alt: "" };
  expect(await codes(PLAIN, [{ after, picture: { file: webp, alt: "" } }])).toEqual([[0, "picture_unread"]]);
  expect(await codes(PLAIN, [{ after, picture: { file: svg, alt: "" } }])).toEqual([[0, "picture_unread"]]);
  expect(await codes(PLAIN, [{ after, picture: { file: png(20, 10).slice(0, -20), alt: "" } }])).toEqual([[0, "picture_unread"]]);
  expect(await codes(PLAIN, [{ after, picture: { file: png(20, 10) } }])).toEqual([[0, "alt_missing"]]);
  expect(await codes(PLAIN, [{ after: "zzzzzz", picture }])).toEqual([[0, "line_unknown"]]);
  expect(await codes(row, [{ after: await named(row, "| a |"), picture }])).toEqual([[0, "between_rows"]]);
  expect(await codes(SHOWN, [{ picture: "zzzzzz.1", width: 20 }])).toEqual([[0, "picture_unknown"]]);
  expect(await codes(SHOWN, [{ picture: id, width: 0 }])).toEqual([[0, "size_unread"]]);
  expect(await codes(SHOWN, [{ picture: id, width: 20 }, { picture: id, alt: "x" }])).toEqual([[1, "picture_named_twice"]]);
  expect(await codes(SHOWN, [{ remove: line }, { picture: id, width: 20 }])).toEqual([[1, "line_removed"]]);
});

const at = async (file: Uint8Array): Promise<Line> => {
  const line = (await linesOf(file)).find((l) => l.pictures.length > 0);
  if (line === undefined) throw new Error("no picture");
  return line;
};
type Line = Awaited<ReturnType<typeof linesOf>>[number];

test("two pictures of one line change in one call, each by its edit, and none where another edit changes the pictures of the line", async () => {
  const both = word(para(run("Left ") + DRAWN(1) + run(" and ") + DRAWN(2) + run(" right.")) + para(run("End.")));
  const { line, text, pictures } = await at(both);
  const [a, b] = [pictures[0]?.id ?? "", pictures[1]?.id ?? ""];
  const r = await changed(both, [{ picture: a, width: 40 }, { picture: b, width: 60 }]);
  expect((await at(r.file)).pictures.map((p) => p.width)).toEqual([40, 60]);
  expect([r.changes.length, r.notes]).toEqual([1, []]);
  const less = await refused(both, [{ line, text: text.replace(/⟦[^⟧]*⟧ and /u, "") }, { picture: b, width: 60 }]);
  expect(less.refused.map((x) => [x.edit, x.code])).toEqual([[1, "line_changed"]]);
  const words = await changed(both, [{ line, text: text.replace("Left", "West") }, { picture: b, width: 60 }]);
  expect((await at(words.file)).pictures.map((p) => p.width)).toEqual([20, 60]);
});

test("a picture moved takes the comment on it along, and a tracked move to the end is one change", async () => {
  const file = word(para(commented(1, DRAWN(1))) + para(run("Two.")) + para(run("End.")), { comments: { 1: "Is this the old quay?" } });
  const { line, text } = await at(file);
  const edits = [{ remove: line }, { after: await named(file, "End."), text }];
  for (const tracked of [false, true]) {
    const r = await changed(file, edits, { tracked });
    expect(partOf(r.file, "/word/comments.xml")).toContain("Is this the old quay?");
    expect(partOf(r.file)).toContain("<w:commentReference");
    if (!tracked) continue;
    expect([...new Set(r.changes.map((c) => c.id))]).toEqual(await pendingIn(r.file));
    expect(await texts(await decided(r.file, "reject"))).toEqual(await texts(file));
    expect(await texts(await decided(r.file, "accept"))).toEqual(["Two.", "End.", text]);
  }
});

test("a picture moved past one line is the line that moved", async () => {
  const file = word(para(run("One.")) + para(run("Two.")) + para(DRAWN(1)) + para(run("End.")));
  const { line, text } = await at(file);
  const edits = [{ remove: line }, { after: await named(file, "One."), text }];
  expect((await changed(file, edits)).changes.map((c) => [c.kind, c.was, c.edit])).toEqual([["moved", text, 1]]);
  const tracked = (await changed(file, edits, { tracked: true })).changes;
  expect(tracked.map((c) => [c.kind, c.was ?? c.now, c.edit])).toEqual([["added", text, 1], ["removed", text, 0]]);
});

test("a file in the inks of print goes in, new and in the place of another, and its line says so", async () => {
  const r = await added(PLAIN, "quay", { file: tiff(60, 30, true), alt: "A plate" });
  expect((await at(r.file)).text).toBe('⟦picture "Picture 1", print colours (CMYK) with no colour profile, alt text "A plate"⟧');
  const { id } = await only(r.file);
  expect((await at((await changed(r.file, [{ picture: id, file: png(20, 10) }])).file)).text).toBe('⟦picture "Picture 1", alt text "A plate"⟧');
});

test("an older group of shapes has the size it is drawn at", async () => {
  const group =
    '<w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:group id="g" style="width:200pt;height:100pt" coordsize="3000,1500"><v:shape id="s" style="width:3000;height:1500"/></v:group></w:pict></w:r>';
  const file = word(para(group) + para(run("End.")));
  const { id, width, height } = await only(file);
  expect([width, height]).toEqual([200, 100]);
  expect(partOf((await changed(file, [{ picture: id, width: 100 }])).file)).toContain('style="width:100pt;height:50pt"');
});

test("a picture among text that runs from right to left, and one in the place of a file's only line", async () => {
  const right = word(para(run("שלום לכולם."), { props: "<w:bidi/>" }) + para(run("עוד שורה."), { props: "<w:bidi/>" }));
  const r = await changed(right, [{ after: (await linesOf(right))[0]?.line ?? "", picture: { file: png(20, 10), alt: "" } }]);
  expect(partOf(r.file)).toMatch(/<w:bidi\/>(?:(?!<\/w:p>).)*<w:drawing>/u);
  const one = word(para(run("[LOGO]")));
  const line = await named(one, "LOGO");
  const logo = await changed(one, [{ remove: line }, { after: line, picture: { file: png(20, 10), alt: "Our mark" } }]);
  expect(await texts(logo.file)).toEqual(['⟦picture "Picture 1", alt text "Our mark"⟧']);
});
