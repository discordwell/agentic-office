// A printed note about the place just after a room's name on a plan goes in that room wherever the room has space: under
// the name and its number tag first, over them where only that is free, at a smaller size where the larger leaves no
// place, and the receipt says which side of the words it is on. A note the room cannot hold prints outside it as
// before, and its flag says about how many characters the room holds; a note cut to that many prints inside.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { addNotes, letterPage, printedNotes, type Box } from "./testing/pdf-written.ts";

afterEach(removeCopies);

/** Three rooms side by side, 90 points wide and 160 high, a name in each and its number in a small box under it. */
const FOOT = 400;
const TOP = 560;
const rule = (x0: number, y0: number, x1: number, y1: number): string =>
  `0 0 0 RG 1 w ${x0} ${y0} m ${x1} ${y1} l S`;
const boxed = (x0: number, y0: number, x1: number, y1: number): string[] => [
  rule(x0, y0, x1, y0),
  rule(x1, y0, x1, y1),
  rule(x1, y1, x0, y1),
  rule(x0, y1, x0, y0),
];
const words = (x: number, y: number, s: string): string =>
  `0 g BT /F1 6.5 Tf ${x} ${y} Td (${s}) Tj ET`;
/** The plan with each room's name on the baseline `y`, its number's box under it. */
const plan = (y: number): Uint8Array =>
  letterPage(
    [
      ["Slipway", "211"],
      ["Pug mill", "212"],
      ["Tallowry", "213"],
    ].flatMap(([name = "", tag = ""], i) => {
      const x = 40 + 90 * i;
      return [
        ...boxed(x, FOOT, x + 90, TOP),
        words(x + 32, y, name),
        ...boxed(x + 33, y - 15, x + 57, y - 4),
        words(x + 39.6, y - 12, tag),
      ];
    }),
  );
const ROOM: Box = [130, FOOT, 220, TOP];
const inside = (r: Box | undefined): boolean =>
  r !== undefined && r[0] >= ROOM[0] && r[1] >= ROOM[1] && r[2] <= ROOM[2] && r[3] <= ROOM[3];

/** The plan with the notes after "Pug mill" saved: each note's box and size, and what the save says. */
async function saved(
  y: number,
  notes: readonly string[],
): Promise<{ at: { rect: Box | undefined; size: number | undefined }[]; said: string }> {
  const file = written("Pottery.pdf", plan(y));
  expect((await runAo(["open", file], {})).exit).toBe(0);
  addNotes(
    file,
    notes.map((n) => `printed in red on page 1 after "Pug mill": ${n}`),
  );
  const said = (await runAo(["save", file], {})).text;
  const all = printedNotes(file);
  const at = notes.map((text) => {
    const n = all.find((p) => p.text === text);
    return { rect: n?.rect, size: n?.size };
  });
  return { at, said };
}

const NOTE =
  "Item 7: the wash basin by this wall drips on the racks, move them 40 in to the left";

describe("a printed note after a room's name", () => {
  it("prints in that room, under the name's number, and the receipt says so", async () => {
    const { at, said } = await saved(486, [NOTE]);
    expect({ inside: inside(at[0]?.rect), under: (at[0]?.rect?.[3] ?? TOP) < 471 }).toEqual({
      inside: true,
      under: true,
    });
    expect(said).toContain("inside the box of ruled lines that holds it, under those words, at 9 pt");
    expect(said).not.toContain("⚑");
  });

  it("prints over the name where the room has space only there", async () => {
    const { at, said } = await saved(430, [NOTE]);
    expect({ inside: inside(at[0]?.rect), over: (at[0]?.rect?.[1] ?? 0) > 436 }).toEqual({
      inside: true,
      over: true,
    });
    expect(said).toContain("inside the box of ruled lines that holds it, above those words, at ");
  });

  it("prints outside a room that cannot hold it, and says how many characters the room holds", async () => {
    const long = `${NOTE}. ${"The racks were moved here in spring and the basin was fitted after them. ".repeat(3).trim()}`;
    const first = await saved(486, [long]);
    expect(inside(first.at[0]?.rect)).toBe(false);
    const holds = Number(
      /⚑ [^\n]*shorten it to about (\d+) characters, what fits inside that box/u.exec(first.said)?.[1],
    );
    expect(holds).toBeGreaterThan(NOTE.length);
    const short = long.slice(0, holds + 1).replace(/\s+\S*$/u, "");
    const next = await saved(486, [short]);
    expect(inside(next.at[0]?.rect)).toBe(true);
  });

  it("shares the room with another note at a smaller size where the larger holds only one of them", async () => {
    const second =
      "Item 8: the shelf over it is loose at one end, fix it to the wall with two more screws";
    const { at } = await saved(530, [NOTE, second]);
    expect(at.map((n) => inside(n.rect))).toEqual([true, true]);
  });
});
