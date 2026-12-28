// How the boxes of a deck's slides stand on them, as read gives it beside a box's line, and what of it is new as change,
// join and check tell it.
import { expect, test } from "vitest";
import { change, check, join, read, type DeckEdit, type DeckLine, type DeckReading, type Note } from "../index.ts";
import { bullets, deck, para, picture, run, shape, table, title } from "../testing/decks.ts";
import { png } from "../testing/pictures.ts";

const how = { author: "Ann Lark" };
const FITS: ReadonlySet<string> = new Set(["words_over", "box_covers", "off_slide"]);
const POINTS = ["The slip opens in March", "Fees rise by 3%", "The loft is swept on Sunday"];
const club = (...more: readonly string[]): Uint8Array => deck([{ id: 256, shapes: title("Boat club") + bullets(...POINTS) + more.join("") }, { id: 257, shapes: title("Fees") + bullets("Two boats") }]);
const FILLED = '<a:solidFill><a:srgbClr val="1F4E79"/></a:solidFill>';
const LONG = Array.from({ length: 14 }, (_, k) => `• Step ${k + 1} is done by the crew before the end of the month, and whoever has not done it by then hears of it`).join("\n");

async function reading(file: Uint8Array, fits = true): Promise<DeckReading> {
  const r = await read(file, { fits });
  if (!r.ok || r.format !== "deck") throw new Error("the deck does not read");
  return r;
}
const wrongIn = async (file: Uint8Array): Promise<DeckLine[]> => (await reading(file)).lines.filter((l) => l.fits !== undefined);
const lineOf = async (file: Uint8Array, words: string): Promise<string> => (await reading(file, false)).lines.find((l) => l.text.includes(words))?.line ?? "";
async function changed(file: Uint8Array, edits: readonly DeckEdit[]): Promise<{ readonly file: Uint8Array; readonly notes: readonly Note[] }> {
  const r = await change(file, edits, how);
  if (!r.ok) throw new Error(r.refused[0]?.said);
  return { file: r.file, notes: r.notes.filter((n) => FITS.has(n.code)) };
}
const codes = (notes: readonly { readonly code: string }[]): string[] => notes.map((n) => n.code);

test("points that run over their box are told with the change that wrote them, with the size of it and what mends it, and not again", async () => {
  const was = club();
  expect(await wrongIn(was)).toEqual([]);
  const long = await changed(was, [{ after: await lineOf(was, "The loft"), text: LONG }]);
  const [box, ...others] = await wrongIn(long.file);
  expect(others).toEqual([]);
  expect(box?.fits).toEqual({ over: { by: expect.any(Number), needs: expect.any(Number) }, said: expect.stringMatching(/^Overflows by [\d.]+ in \(needs [\d.]+ in\): .*to keep its words inside\.$/u) });
  const { by = 0, needs = 0 } = box?.fits?.over ?? {};
  // In points, as a box's place is.
  expect(needs - by).toBeCloseTo(box?.box?.[3] ?? 0, 0);
  const said = box?.fits?.said ?? "";
  expect(long.notes).toEqual([{ code: "words_over", line: box?.line, slide: 1, said: `Slide 1, content ${box?.line}: ${said.charAt(0).toLowerCase()}${said.slice(1)}` }]);
  // Read without asking for it, the lines are the same but for `fits`.
  expect((await reading(long.file, false)).lines).toEqual((await reading(long.file)).lines.map(({ fits: _fits, ...l }) => l));
  expect((await changed(long.file, [{ line: await lineOf(long.file, "Boat club"), words: "Sail club" }])).notes).toEqual([]);
  // Words that run further over than they did are told anew.
  expect(codes((await changed(long.file, [{ after: await lineOf(long.file, "The loft"), text: "• One more\n• And one more" }])).notes)).toEqual(["words_over"]);
});

test("a box over another one's words is told, and a caption on a picture, words on a card and a badge on its edge are not", async () => {
  const card = shape({ id: 20, name: "Card", at: [1, 4.6, 4, 2], words: [""], look: FILLED });
  const file = deck([{ id: 256, shapes: title("Boat club") + bullets(...POINTS) + card + picture(21, "rId7", [7, 4.2, 4, 2.6]), media: { rId7: png(40, 26) } }]);
  const head = await lineOf(file, "# slide");
  const meant = await changed(file, [
    { after: head, text: "text box · x 7.20 y 6.20 w 3.00 h 0.40: Our boats in May" },
    { after: head, text: "text box · x 1.20 y 5.00 w 3.40 h 0.60: Ask at the gate" },
    { after: head, text: "oval · x 0.80 y 4.40 w 0.40 h 0.40 · fill accent2: 1" },
    { after: head, text: "rounded rectangle · x 4.60 y 5.40 w 0.80 h 0.30 · fill accent2: New" },
  ]);
  expect(meant.notes).toEqual([]);
  expect(await wrongIn(meant.file)).toEqual([]);
  const over = await changed(file, [{ after: head, text: "text box · x 1.00 y 1.90 w 5.00 h 0.50: Over the points" }]);
  const [content, box] = [(await reading(over.file)).lines.find((l) => l.text.startsWith("content")), (await wrongIn(over.file))[0]];
  expect(box?.fits).toEqual({ covers: [{ line: content?.line, wide: expect.any(Number), high: expect.any(Number) }], said: expect.stringMatching(new RegExp(`^In front of content ${content?.line}, overlapping it by [\\d.]+ × [\\d.]+ in`, "u")) });
  expect(over.notes).toMatchObject([{ code: "box_covers", line: box?.line, slide: 1 }]);
});

test("words, a picture and a whole box off the slide are told, and a shape without words that runs off it is not", async () => {
  const file = club();
  const head = await lineOf(file, "# slide");
  const at = async (text: string): Promise<string[]> => (await changed(file, [{ after: head, text }])).notes.map((n) => `${n.code} ${/past the slide's \w+|wholly off/u.exec(n.said)?.[0] ?? n.said}`);
  expect(await at("text box · x 12.00 y 5.50 w 3.00 h 0.50: The crew meets on Monday")).toEqual(["off_slide past the slide's right"]);
  expect(await at("text box · x 14.00 y 5.50 w 3.00 h 0.50: Monday")).toEqual(["off_slide wholly off"]);
  expect(await at("oval · x 12.00 y 5.50 w 3.00 h 3.00 · fill accent1")).toEqual([]);
  const wide = await changed(file, [{ on: head, bytes: png(40, 10), alt: "Boats", box: [700, 380, 400, 100] }]);
  expect((await wrongIn(wide.file)).map((l) => l.fits?.outside)).toEqual([{ side: "right", by: 140, wholly: false }]);
  // A picture along a whole side of the slide is set so.
  expect((await changed(file, [{ on: head, bytes: png(40, 80), alt: "Boats", box: [700, -10, 400, 560] }])).notes.filter((n) => n.code === "off_slide")).toEqual([]);
});

test("words that do not break into lines are told where they leave their filled box or the slide", async () => {
  const NONE = "<a:bodyPr/>";
  const loose = (id: number, at: readonly [number, number, number, number], words: string, look = ""): string => shape({ id, at, words: [words], look }).replace(NONE, '<a:bodyPr wrap="none"/>');
  const long = "The crew meets on Monday at the gate";
  const file = deck([{ id: 256, shapes: title("Boat club") + loose(20, [1, 2, 1.5, 0.5], long, FILLED) + loose(21, [1, 4, 1.5, 0.5], long) + loose(22, [11.5, 5, 1.5, 0.5], long) }]);
  const [sides, edge, ...more] = await wrongIn(file);
  expect(more).toEqual([]);
  expect(sides).toMatchObject({ shape: 20, fits: { over: { by: expect.any(Number), needs: expect.any(Number), across: true }, said: expect.stringMatching(/^Overflows its sides by /u) } });
  expect(edge).toMatchObject({ shape: 22, fits: { outside: { side: "right", wholly: false }, said: expect.stringMatching(/^Its words run [\d.]+ in past the slide's right edge\.$/u) } });
});

test("a box that grows with its words over the next one, and words that run off the panel they are drawn on, are told", async () => {
  const grows = '<a:bodyPr><a:spAutoFit/></a:bodyPr>';
  const words = Array.from({ length: 6 }, (_, k) => `Step ${k + 1} is done`);
  const own = shape({ id: 20, at: [1, 3, 4, 0.5], words }).replace("<a:bodyPr/>", grows);
  const file = deck([{ id: 256, shapes: title("Boat club") + own + shape({ id: 21, at: [1, 4, 4, 0.5], words: ["Ask at the gate"] }) }]);
  expect((await wrongIn(file)).map((l) => [l.shape, l.fits?.covers?.length])).toEqual([[21, 1]]);
  const panel = deck([{ id: 256, shapes: title("Boat club") + shape({ id: 30, name: "Panel", at: [1, 3, 5, 1], words: [""], look: FILLED }) + shape({ id: 31, at: [1.1, 3.1, 4.8, 1.8], words }) }]);
  const [off, ...others] = await wrongIn(panel);
  expect(others).toEqual([]);
  expect(off).toMatchObject({ shape: 31, fits: { over: { by: expect.any(Number) }, said: expect.stringMatching(/^Words run [\d.]+ in past the foot of the band they are drawn on, \w+; /u) } });
});

test("a table that is too high for its slide says the height it needs", async () => {
  const file = deck([{ id: 256, shapes: title("Fees") + table(4, Array.from({ length: 16 }, (_, k) => [`Boat ${k}`, "120"])) }]);
  const [grid, ...more] = await wrongIn(file);
  expect(more).toEqual([]);
  // Sixteen rows of 0.4 in from 2 in down, on a slide 7.5 in high.
  expect(grid?.fits?.over).toEqual({ by: expect.closeTo(0.9 * 72, 0), needs: expect.closeTo(6.4 * 72, 0) });
  expect(grid?.fits?.outside).toBeUndefined();
});

test("a slide made like one that had something wrong tells only what is worse on it", async () => {
  const was = club();
  const { file } = await changed(was, [{ after: await lineOf(was, "The loft"), text: LONG }]);
  const [first, point] = [await lineOf(file, "# slide"), await lineOf(file, "The loft")];
  const copy = await changed(file, [{ like: first, after: first }]);
  expect(copy.notes).toEqual([]);
  expect(await check(copy.file, { against: file })).toMatchObject({ found: [] });
  expect((await changed(file, [{ like: first, after: first, edits: [{ after: point, text: LONG }] }])).notes).toMatchObject([{ code: "words_over", slide: 2 }]);
});

test("the text size that is offered holds the words, also where empty lines between them keep a larger one", async () => {
  const empty = '<a:p><a:endParaRPr sz="2400"/></a:p>';
  const lines = ["Slip", "", "Loft", "", "Gate", ""].map((w) => (w === "" ? empty : para(run(w, 'sz="2400"/>'))));
  const file = deck([{ id: 256, shapes: title("Boat club") + shape({ id: 9, at: [1, 1.8, 3, 2.35], words: [...lines, para(run("Boats", 'sz="2400"/>'))], look: FILLED }) }]);
  const [box] = await wrongIn(file);
  const size = /`(text [\d.]+ pt)`/u.exec(box?.fits?.said ?? "")?.[1];
  expect(size).toBeDefined();
  expect(box?.fits?.said).toContain(`on the line ${box?.line}`);
  const done = await changed(file, [{ line: box?.line ?? "", text: `rectangle · ${size}` }]);
  expect(await wrongIn(done.file)).toEqual([]);
});

test("words in a face whose widths ao does not know are told where they run over in any face, with an about", async () => {
  const aptos = (count: number): Uint8Array => deck([{ id: 256, shapes: title("Boat club") + shape({ id: 9, at: [1, 1.8, 6, 1.5], words: Array.from({ length: count }, (_, k) => para(run(`Step ${k + 1} is done by the crew`, 'sz="1800"><a:latin typeface="Aptos"/></a:rPr>'))), look: FILLED }) }]);
  expect(await wrongIn(aptos(5))).toEqual([]);
  expect((await wrongIn(aptos(12)))[0]?.fits?.said).toMatch(/^Overflows by about [\d.]+ in \(needs about [\d.]+ in, measured with a font of other widths\)/u);
});

test("a join tells what came of both sides together, and not what one of them had", async () => {
  const base = club();
  const loft = await lineOf(base, "The loft");
  const half = LONG.split("\n");
  const [theirs, now] = [await changed(base, [{ after: await lineOf(base, "The slip"), text: half.slice(0, 3).join("\n") }]), await changed(base, [{ after: loft, text: half.slice(3, 6).join("\n") }])];
  expect([...theirs.notes, ...now.notes]).toEqual([]);
  const joined = async (a: Uint8Array, b: Uint8Array): Promise<string[]> => {
    const r = await join({ base, theirs: a, now: b }, how);
    if (!r.ok) throw new Error(r.refused[0]?.said);
    return codes(r.notes).filter((c) => FITS.has(c));
  };
  expect(await joined(theirs.file, now.file)).toEqual(["words_over"]);
  const long = await changed(base, [{ after: loft, text: LONG }]);
  const fees = await changed(base, [{ line: await lineOf(base, "Two boats"), words: "Three boats" }]);
  expect([await joined(long.file, fees.file), await joined(fees.file, long.file)]).toEqual([[], []]);
});

test("check finds all of it in a deck, and against the deck as it was what is new", async () => {
  const was = club();
  const over = await changed(was, [{ after: await lineOf(was, "The loft"), text: LONG }]);
  const both = await changed(over.file, [{ after: await lineOf(over.file, "# slide"), text: "text box · x 14.00 y 5.50 w 3.00 h 0.50: Monday" }]);
  const found = async (against?: Uint8Array): Promise<string[]> => {
    const r = await check(both.file, against === undefined ? {} : { against });
    if (!r.ok) throw new Error(r.refused[0]?.said);
    return codes(r.found).filter((c) => FITS.has(c));
  };
  expect([await found(), await found(over.file), await found(was)]).toEqual([["words_over", "off_slide"], ["off_slide"], ["words_over", "off_slide"]]);
  expect(await check(was)).toMatchObject({ found: [] });
});
