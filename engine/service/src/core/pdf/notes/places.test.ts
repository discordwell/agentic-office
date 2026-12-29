// Where a note goes on a page: beside what it is about and level with it, clear of what the page prints, a printed one
// inside its room, cell or box where that holds it.
import { expect, test } from "vitest";
import type { PdfAnnotateItem } from "@agentic-office/contracts";
import type { OpId, PdfOp, Rect } from "@agentic-office/types";
import { arrayOf, dictOf } from "../objects/index.ts";
import { textString } from "../read/index.ts";
import { pathObject, type FakePage, type TextRun } from "../read/testing/engine.ts";
import { FB, formOf } from "../testing/form.ts";
import { resolveNotes } from "./resolve.ts";
import { buildNotes } from "./write.ts";

type Item = (page: Awaited<ReturnType<typeof formOf>>["model"]) => PdfAnnotateItem;
interface Note {
  readonly rect: Rect;
  readonly icon: string | null;
}

/** The notes these items write on a page, in the items' order, and the page as it is read. */
async function noted(drawn: FakePage, ...items: readonly Item[]) {
  const { doc, model } = await formOf({ boxes: [], ...drawn });
  const asked = resolveNotes(model, model, { base: 0, items: items.map((i) => i(model)) }, FB);
  if (!asked.ok) throw new Error(asked.reason.code);
  const by = { author: "", date: "2026-12-01T00:00:00.000Z" };
  const built = buildNotes(doc, model, asked.ops.map((note: PdfOp, i) => ({ op: (i + 1) as OpId, note, by })) as never, 0);
  if (typeof built === "string" || "unplaced" in built) throw new Error("no place");
  const notes: Note[] = [];
  for (const c of built.changes) {
    const d = dictOf(c.value);
    const [id, icon] = [d?.get("NM"), d?.get("Name")];
    const op = id?.t === "str" ? /-op(\d+)/u.exec(textString(id.v))?.[1] : undefined;
    const [x0 = 0, y0 = 0, x1 = 0, y1 = 0] = (arrayOf(d?.get("Rect")) ?? []).map((v) => (v.t === "num" ? v.v : 0));
    if (op !== undefined) notes[Number(op) - 1] = { rect: { x0, top: 792 - y1, x1, bottom: 792 - y0 }, icon: icon?.t === "name" ? icon.v : null };
  }
  return { notes, note: notes[0]?.rect ?? { x0: 0, top: 0, x1: 0, bottom: 0 }, lines: (model.pages[0]?.lines ?? []).map((l) => l.rect), built, asked };
}
const on = (text: string, more: Partial<PdfAnnotateItem> = {}): Item => () => ({ note: "Why is it so?", at: { text, page: "1" }, ...more }) as PdfAnnotateItem;
const printed = (note: string, text: string): Item => on(text, { note, printed: true } as Partial<PdfAnnotateItem>);
const run = (text: string, x: number, baseline: number, size = 10): TextRun => ({ text, x, baseline, size });
const lined = (...rects: readonly Rect[]): NonNullable<FakePage["objects"]> => rects.map((r, k) => pathObject(k, r, null, "#000000"));
const across = (y: number, x0: number, x1: number): Rect => ({ x0, top: y - 0.5, x1, bottom: y + 0.5 });
const down = (x: number, top: number, bottom: number): Rect => ({ x0: x - 0.5, top, x1: x + 0.5, bottom });
const level = (a: Rect, b: Rect | undefined): boolean => b !== undefined && a.top < b.bottom && b.top < a.bottom;
const inside = (a: Rect, b: Rect): boolean => a.x0 >= b.x0 && a.x1 <= b.x1 && a.top >= b.top && a.bottom <= b.bottom;
const meets = (a: Rect, b: Rect): boolean => a.x0 < b.x1 && b.x0 < a.x1 && level(a, b);

test("an icon stands just after the words of a short line, in the margin beside a long one, and clear of a shaded bar", async () => {
  const short = await noted({ runs: [run("The section goes on here.", 72, 100), run("7.1 Parking.", 72, 160)] }, on("Parking."));
  expect(level(short.note, short.lines[1])).toBe(true);
  expect(short.note.x0 - (short.lines[1]?.x1 ?? 0)).toBeGreaterThanOrEqual(0);
  expect(short.note.x0 - (short.lines[1]?.x1 ?? 0)).toBeLessThan(12);
  const words = "Opening words of a long line that runs on across the page to its far end.";
  const long = await noted({ runs: [0, 1, 2].map((i) => run(`${i} ${words}`, 72, 100 + 12 * i)) }, on("1 Opening"));
  expect(level(long.note, long.lines[1])).toBe(true);
  expect(long.note.x1).toBeLessThanOrEqual(72);
  const bar = { x0: 180, top: 80, x1: 600, bottom: 112 };
  const beside = await noted({ runs: [run("Section 2. Income", 72, 100)], objects: [pathObject(0, bar, "#d0d0d0")] }, on("Income"));
  expect(meets(beside.note, bar)).toBe(false);
});

test("notes on near lines stand each by its own, in the same places whatever order they are written in", async () => {
  const names = { runs: [run("First name on the list", 72, 100), run("Second name on the list", 72, 112)] };
  const [one, two] = [on("First name"), on("Second name")];
  const a = await noted(names, one, two);
  const b = await noted(names, two, one);
  expect(b.notes.map((n) => n.rect)).toEqual([a.notes[1]?.rect, a.notes[0]?.rect]);
  expect(a.notes.map((n, i) => level(n.rect, a.lines[i]))).toEqual([true, true]);
  expect(a.notes[0] && a.notes[1] && meets(a.notes[0].rect, a.notes[1].rect)).toBe(false);
});

test("a note for what was taken out has an insert mark just after the words before it", async () => {
  const { notes, lines } = await noted({ runs: [run("The first line ends here.", 72, 100), run("Short.", 72, 120)] }, on("ends here.", { after: true } as Partial<PdfAnnotateItem>));
  expect(notes[0]?.icon).toBe("Insert");
  const gap = (notes[0]?.rect.x0 ?? 0) - (lines[0]?.x1 ?? 0);
  expect(gap >= 0 && gap < 12).toBe(true);
});

test("words are found over the end of a line, a place by its share of the page, and words the page lacks are refused", async () => {
  const text = { runs: ["The board will hear comments on", "the proposed fee in the Board", "Room at 6 pm."].map((t, i) => run(t, 72, 110 + 12 * i)) };
  const placeOf = async (item: Item): Promise<unknown> => (await noted(text, item)).asked.ops.map((op) => (op.op === "note" ? op.on : null))[0];
  // "comments" is the 21st letter of the first line, each letter 5 pt on.
  expect(await placeOf(on("comments on the proposed fee"))).toMatchObject({ quoted: "comments on the proposed fee", top: 103 });
  expect(await placeOf(on("proposed fee"))).toMatchObject({ top: 115 });
  expect(await placeOf(() => ({ note: "Ask.", spot: { page: "1", down: 0.5 } }))).toMatchObject({ top: 396 });
  await expect(noted(text, on("Board Hall"))).rejects.toThrow("quote_not_found");
});

test("a printed note is set smaller in the margin level with its line before it leaves the line", async () => {
  const full = (y: number): TextRun => run("Every line of this page is full across its width, so that the text reaches the right margin's edge.", 40, y);
  const { note, lines } = await noted({ runs: [full(100), run("Its second line says otherwise, and so it is the one that the note is about, for all of its width here.", 40, 114), full(170)] }, printed("Kept back under rule 4", "says otherwise"));
  expect(level(note, lines[1])).toBe(true);
  expect(note.x0 >= (lines[1]?.x1 ?? 0) || note.x1 <= 40).toBe(true);
});

/** A building of three rooms from 100 to 400 and from 100 to 300, a name in each. */
const ROOMS: readonly Rect[] = [[100, 170], [170, 260], [260, 400]].map(([x0 = 0, x1 = 0]) => ({ x0, top: 100, x1, bottom: 300 }));
const WALLS = [across(100, 99.5, 400.5), across(300, 99.5, 400.5), ...[100, 170, 260, 400].map((x) => down(x, 100, 300))];
const NAMES = [run("Dovecote", 115, 140, 8), run("Loomhall", 200, 140, 8), run("Glazing lab", 310, 140, 8)];

test("a printed note about a room of a plan stands in that room, over the steps drawn in it", async () => {
  const steps = Array.from({ length: 10 }, (_, k) => across(200 + 10 * k, 110, 160));
  const page = { runs: NAMES, objects: lined(...WALLS, ...steps, down(135, 195, 300)) };
  for (const [name, room] of [["Dovecote", 0], ["Glazing lab", 2]] as const) {
    const { note } = await noted(page, printed("Two crates stand in front of the door. Move them.", name));
    expect(ROOMS.map((r) => inside(note, r))).toEqual(ROOMS.map((_, i) => i === room));
    expect(steps.filter((s) => meets(s, note))).toEqual([]);
  }
});

test("a printed note about a small ruled box stands in it where it fits, else beside it on the same level, and says so", async () => {
  const box = { x0: 450, top: 600, x1: 530, bottom: 670 };
  const page = {
    runs: [run("The night crew checks each bay before the morning shift.", 60, 80), run("Larder", 456, 640, 9)],
    objects: lined(across(600, 450, 530), across(670, 450, 530), down(450, 600, 670), down(530, 600, 670)),
  };
  const long = "The back door does not shut by itself and its latch has gone, so the door stands open all night; fit a closer and a new latch before the next check.";
  const [fits, not] = [await noted(page, printed("Fit a closer.", "Larder")), await noted(page, printed(long, "Larder"))];
  expect([inside(fits.note, box), inside(not.note, box), not.built.added[0]?.printed?.outside]).toEqual([true, false, true]);
  expect([fits, not].map((n) => n.note.top < 640 && n.note.bottom > 630)).toEqual([true, true]);
});

test("a printed note about a black box in a table keeps to the box's cell and crosses no rule", async () => {
  const rules = [...[90, 104, 118, 132].map((y) => across(y, 54, 558)), ...[54, 130, 380, 558].map((x) => down(x, 90, 132))];
  const black = pathObject(rules.length, { x0: 134, top: 106, x1: 190, bottom: 116 }, "#000000");
  const page = { runs: [run("Name", 58, 101), run("Jo Smith", 134, 101), run("Phone", 58, 115), run("Contacted by letter", 384, 115), run("Typed, attached", 134, 129)], objects: [...lined(...rules), black] };
  const { note } = await noted(page, (m) => ({ note: "Kept back under rule 4", field: m.pages[0]?.darkBoxes[0]?.anchor ?? "", printed: true }));
  expect(rules.filter((r) => meets(r, note))).toEqual([]);
  expect(inside(note, { x0: 130, top: 104, x1: 380, bottom: 118 })).toBe(true);
});
