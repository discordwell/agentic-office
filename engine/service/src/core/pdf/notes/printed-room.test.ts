// A printed note about a room's name on a plan goes inside that room, though the room is too narrow for it beside the
// name: level with the name, the free space lies in the rooms beside it, and a note there reads as about them. A name
// in a small box of its own is in the room around that box; steps drawn in a room, their walking line meeting one
// wall, leave it a room.
import type { Rect } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { pathObject, type TextRun } from "../read/testing/engine.ts";
import { onePage, written } from "./testing/written.ts";

const NOTE =
  "Two crates stand in front of the door here. Move them and keep a clear path to the door.";
/** A plan's walls, 1 point thick: a building from x 100 to 400 and y 100 to 300, cut in three rooms. */
const ROOMS: readonly Rect[] = [
  { x0: 100, top: 100, x1: 170, bottom: 300 },
  { x0: 170, top: 100, x1: 260, bottom: 300 },
  { x0: 260, top: 100, x1: 400, bottom: 300 },
];
const walls = (): Rect[] => [
  ...[100, 300].map((y) => ({ x0: 99.5, top: y - 0.5, x1: 400.5, bottom: y + 0.5 })),
  ...[100, 170, 260, 400].map((x) => ({ x0: x - 0.5, top: 100, x1: x + 0.5, bottom: 300 })),
];
/** Each room's name at size 8, near its top, the first room's number in a box of its own under its name. */
const NAMES: readonly TextRun[] = [
  { text: "Dovecote", x: 115, baseline: 140, size: 8 },
  { text: "T-2", x: 128, baseline: 158, size: 8 },
  { text: "Loomhall", x: 200, baseline: 140, size: 8 },
  { text: "Glazing lab", x: 310, baseline: 140, size: 8 },
];
const NUMBER_BOX: Rect = { x0: 122, top: 149, x1: 148, bottom: 161 };
const sides = (r: Rect): Rect[] => [
  { x0: r.x0, top: r.top - 0.25, x1: r.x1, bottom: r.top + 0.25 },
  { x0: r.x0, top: r.bottom - 0.25, x1: r.x1, bottom: r.bottom + 0.25 },
  { x0: r.x0 - 0.25, top: r.top, x1: r.x0 + 0.25, bottom: r.bottom },
  { x0: r.x1 - 0.25, top: r.top, x1: r.x1 + 0.25, bottom: r.bottom },
];
const inside = (r: Rect, room: Rect): boolean =>
  r.x0 >= room.x0 && r.x1 <= room.x1 && r.top >= room.top && r.bottom <= room.bottom;

async function plan(): Promise<Awaited<ReturnType<typeof onePage>>> {
  const lines = [...walls(), ...sides(NUMBER_BOX)];
  return onePage({
    runs: [{ text: "Ground floor", x: 100, baseline: 80, size: 12 }, ...NAMES],
    objects: lines.map((r, k) => pathObject(k, r, null, "#000000")),
  });
}

describe("a printed note about a room's name on a plan", () => {
  test("sits inside that room, though the room is too narrow beside the name", async () => {
    const { doc, model } = await plan();
    const { notes } = written(doc, model, [
      { note: NOTE, at: { text: "Dovecote", page: "1" }, printed: true },
    ]);
    const note = notes.get(1)?.rect;
    if (note === undefined) throw new Error("no note");
    expect(ROOMS.map((room) => inside(note, room))).toEqual([true, false, false]);
  });

  test("about a number in a box of its own, sits in the room around that box", async () => {
    const { doc, model } = await plan();
    const { notes } = written(doc, model, [
      { note: NOTE, at: { text: "T-2", page: "1" }, printed: true },
    ]);
    const note = notes.get(1)?.rect;
    if (note === undefined) throw new Error("no note");
    expect(ROOMS.map((room) => inside(note, room))).toEqual([true, false, false]);
  });

  test("in a wide room, sits inside it by its name", async () => {
    const { doc, model } = await plan();
    const { notes } = written(doc, model, [
      { note: NOTE, at: { text: "Glazing lab", page: "1" }, printed: true },
    ]);
    const note = notes.get(1)?.rect;
    if (note === undefined) throw new Error("no note");
    expect(ROOMS.map((room) => inside(note, room))).toEqual([false, false, true]);
  });
});

describe("a printed note about the name of a room with steps drawn in it", () => {
  test("sits in the room's free part above the steps, though their walking line meets the wall below", async () => {
    // Steps from y 200 down: treads clear of the walls, a walking line from just above the first to the wall at 300.
    const steps = [
      ...Array.from({ length: 10 }, (_, k) => ({
        x0: 110,
        top: 200 + 10 * k - 0.25,
        x1: 160,
        bottom: 200 + 10 * k + 0.25,
      })),
      { x0: 134.75, top: 195, x1: 135.25, bottom: 300 },
    ];
    const { doc, model } = await onePage({
      runs: [{ text: "Hoist", x: 120, baseline: 140, size: 8 }],
      objects: [...walls(), ...steps].map((r, k) => pathObject(k, r, null, "#000000")),
    });
    const { notes } = written(doc, model, [
      {
        note: "Clear the crates off the steps and keep them clear.",
        at: { text: "Hoist", page: "1" },
        printed: true,
      },
    ]);
    const note = notes.get(1)?.rect;
    if (note === undefined) throw new Error("no note");
    expect(ROOMS.map((room) => inside(note, room))).toEqual([true, false, false]);
    expect(
      steps.filter(
        (s) => s.top < note.bottom && s.bottom > note.top && s.x0 < note.x1 && s.x1 > note.x0,
      ),
    ).toEqual([]);
  });
});

/** The note written, with where the update says it went; null where the save refused it. */
function placedOrNot(
  page: Awaited<ReturnType<typeof onePage>>,
  note: string,
  text: string,
): { rect: Rect; outside: boolean | undefined } | null {
  try {
    const w = written(page.doc, page.model, [{ note, at: { text, page: "1" }, printed: true }]);
    const rect = w.notes.get(1)?.rect;
    return rect === undefined ? null : { rect, outside: w.added[0]?.printed?.outside };
  } catch {
    return null;
  }
}

describe("a printed note about an entry of a table ruled down its columns, with no rules between its rows", () => {
  test("keeps the entry's row: its first line is level with that row", async () => {
    // Ruled round its edge and down its five columns, a rule under its head, ten rows of 9 pt text 14 pt apart.
    const cols = [60, 160, 260, 360, 460, 560];
    const [top, head, bottom] = [270, 288, 434];
    const rules = [
      ...[top, head, bottom].map((y) => ({ x0: 60, top: y - 0.5, x1: 560, bottom: y + 0.5 })),
      ...cols.map((x) => ({ x0: x - 0.5, top, x1: x + 0.5, bottom })),
    ];
    const rows = Array.from({ length: 10 }, (_, r) =>
      [`P${r + 1}`, r === 4 ? "T-48" : `G${r + 1}`, `${20 + r}`, "Done", "Ann"].map((text, c) => ({
        text,
        x: (cols[c] ?? 0) + 6,
        baseline: head + 12 + 14 * r,
        size: 9,
      })),
    ).flat();
    const page = await onePage({
      runs: rows,
      objects: rules.map((r, k) => pathObject(k, r, null, "#000000")),
    });
    const at = placedOrNot(
      page,
      "Tag T-48 was swapped at the dock: write the new tag number in this row.",
      "T-48",
    );
    const baseline = head + 12 + 14 * 4;
    expect(at !== null && at.rect.top < baseline && at.rect.top > baseline - 14).toBe(true);
  });
});

describe("a printed note about a name in a small ruled box on a page of text", () => {
  // An 80 by 70 box with a name in it, and a paragraph far above it: no other box of ruled lines on the page.
  const box = { x0: 450, top: 600, x1: 530, bottom: 670 };
  const page = (): ReturnType<typeof onePage> =>
    onePage({
      runs: [
        { text: "The night crew checks each bay before the morning shift.", x: 60, baseline: 80 },
        { text: "Larder", x: 456, baseline: 640, size: 9 },
      ],
      objects: sides(box).map((r, k) => pathObject(k, r, null, "#000000")),
    });

  test("goes beside the box, level with the name, where it has no room inside, and says it is outside", async () => {
    const long =
      "The back door does not shut by itself and its latch has gone, so the door stands open all night; fit a closer and a new latch before the next check.";
    const at = placedOrNot(await page(), long, "Larder");
    expect(
      at === null
        ? null
        : {
            inside: inside(at.rect, box),
            level: at.rect.top < 640 && at.rect.bottom > 630,
            outside: at.outside,
          },
    ).toEqual({ inside: false, level: true, outside: true });
  });

  test("sits inside the box, level with the name, where it fits there", async () => {
    const at = placedOrNot(await page(), "Fit a closer.", "Larder");
    expect(
      at === null
        ? null
        : { inside: inside(at.rect, box), level: at.rect.top < 640 && at.rect.bottom > 630 },
    ).toEqual({ inside: true, level: true });
  });
});
