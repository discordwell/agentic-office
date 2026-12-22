// Where a picture on the slide masters stands among the words of the slides that draw it: a ⚑ where a title's or a
// body's words run into it, a note where it only stands in their place, each with a place clear on every slide.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterAll, expect, test } from "vitest";
import type { Box } from "@agentic-office/types";
import { freePlace } from "./deck/free-place.ts";
import { ao, edit } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { deckOf, pointSlide, savedDeck } from "./testing/foot.ts";
import { framedSquarePng } from "./testing/png.ts";

afterAll(removeCopies);

const LONG = "Van routes and depot hours this winter";
const masterMd = (file: string): string => join(`${file}.ao`, "master.md");
const read = (file: string): string => readFileSync(masterMd(file), "utf8");
const PLACE = /`x ([\d.]+) y ([\d.]+) w ([\d.]+) h ([\d.]+)` \((?:top|bottom) right\)/u;

async function deck(...titles: string[]): Promise<string> {
  const file = await deckOf("depot.pptx", titles.map((t) => pointSlide(t)));
  writeFileSync(join(dirname(file), "logo.png"), framedSquarePng(40, 4, 35));
  return file;
}
/** The logo put on every master at the box, saved. */
async function put(file: string, box: string): Promise<string> {
  const line = `picture · ${box}: logo.png\n  alt: Depot logo\n`;
  writeFileSync(masterMd(file), read(file).replace(/^## /mu, () => `${line}\n## `));
  const saved = await ao("save", file);
  expect(saved).toMatchObject({ exit: 0 });
  return saved.text;
}
const TITLE = "x 6.00 y 0.70 w 0.70 h 0.70";
const inch = (v: number): number => v / 914_400;
const meet = (a: Box, b: Box): boolean =>
  a.x < b.x + b.w && b.x < a.x + a.w && a.y < b.y + b.h && b.y < a.y + a.h;

/** The boxes of the places and slide pieces a picture on the master stands among, and the picture's own. */
function placed(file: string): { own: Box | undefined; others: Box[] } {
  const { deck: d } = savedDeck(file);
  const layouts = d.masters.flatMap((m) => m.layouts).filter((l) => d.slides.some((s) => s.layout === l.part));
  return {
    own: d.masters[0]?.shapes.find((p) => p.alt === "Depot logo")?.box,
    others: [
      ...layouts.flatMap((l) => l.placeholders.filter((p) => !["ftr", "dt"].includes(p.type)).flatMap((p) => p.box ?? [])),
      ...d.slides.flatMap((s) => s.pieces.map((p) => p.box)),
    ],
  };
}

test("a picture in the title's place no title reaches is noted with a clear place, which it then keeps", async () => {
  const file = await deck("Van routes", "Depot hours");
  const said = await put(file, TITLE);
  expect(said).toMatch(/It stands in the title place of the layouts? ".*", where longer words would run into it; it is clear/u);
  expect(said).not.toContain("⚑");
  const note = / {2}- it stands in the title place .*/u.exec(read(file))?.[0] ?? "";
  const [, ...box] = PLACE.exec(note) ?? [];
  expect(box).toHaveLength(4);
  const [x, y, w, h] = box;
  writeFileSync(masterMd(file), read(file).replace(/(\{\w+\} picture ".*?") · x .*/u, `$1 · x ${x} y ${y} w ${w} h ${h}`));
  const moved = await ao("save", file);
  expect(moved).toMatchObject({ exit: 0 });
  expect(moved.text).not.toContain("run into it");
  const { own, others } = placed(file);
  expect(own).toBeDefined();
  expect(others.filter((o) => own !== undefined && meet(own, o))).toEqual([]);
  expect(inch(own?.w ?? 0)).toBeGreaterThan(0.34);
});

test("a title that runs into it is a ⚑ in master.md and in the receipt, with a clear place, until one gives way", async () => {
  const file = await deck(LONG, "Depot hours");
  const said = await put(file, TITLE);
  const flag = / {2}⚑ the words of \{\w+\} on slide 2 run into it: it is clear on every slide at .*, or use fewer words there/u;
  expect(read(file)).toMatch(flag);
  expect(said).toMatch(/^New ⚑ .*\n- master\.md line \d+ \{\w+\} picture ".*?": ⚑ the words of/mu);
  expect(said).toMatch(/Faults new since ao open .*\n- master\.md line \d+ .*run into it/u);
  edit(file, 2, new RegExp(`\\} ${LONG}$`, "u"), (l) => l.replace(LONG, "Van routes"));
  const after = await ao("save", file);
  expect(after.text).not.toContain("run into it: ");
  expect(read(file)).not.toContain("⚑");
});

test("a longer title written after it is told in the save that writes it", async () => {
  const file = await deck("Van routes", "Depot hours");
  await put(file, TITLE);
  edit(file, 3, /\} Depot hours$/u, (l) => l.replace("Depot hours", LONG));
  const saved = await ao("save", file);
  expect(saved.text).toMatch(/- master\.md line \d+ .*⚑ the words of \{\w+\} on slide 3 run into it/u);
});

test("the example master.md gives is clear on every slide", async () => {
  const file = await deck("Van routes", "Depot hours");
  const example = /`picture · (x [\d.]+ y [\d.]+ w [\d.]+ h [\d.]+): logo\.png` \(clear on every slide there\)/u.exec(read(file))?.[1];
  expect(example).toBeDefined();
  const said = await put(file, example ?? "");
  expect(said).not.toMatch(/run into it|stands in/u);
  const { own, others } = placed(file);
  expect(others.filter((o) => own !== undefined && meet(own, o))).toEqual([]);
});

test("a picture past the slide's edge is a ⚑ with a clear place, not a logo every slide is said to draw", async () => {
  const file = await deck("Van routes", "Depot hours");
  const said = await put(file, "x 13.00 y 0.10 w 0.70 h 0.70");
  expect(said).toMatch(
    /- master\.md line \d+ \{\w+\} picture ".*?": ⚑ it runs 0\.37 in past the slide's right edge: it is clear on every slide at `x/u,
  );
  expect(said).toMatch(/Faults new since ao open .*\n- master\.md line \d+ .*0\.37 in past/u);
});

// A slide whose title fills the head but for its last inch, and whose body and foot fill the rest.
const FULL = { w: 10, h: 5.63, left: 0.5, right: 9.5, foot: null };
const taken = [
  { x: 0.3, y: 0.25, w: 9.4, h: 0.9 },
  { x: 0.02, y: 1.2, w: 9.96, h: 4.4 },
  { x: 0.02, y: 0.02, w: 8.9, h: 0.23 },
];

test("where no corner in line with the content has room, the place is nearer the slide's edge", () => {
  const bar = { x: 0.3, y: 0.55, w: 9.4, h: 0.6 };
  const place = freePlace({ w: 0.8, h: 0.35 }, { ...FULL, taken: [bar, ...taken.slice(1)] });
  expect(place?.corner).toBe("top right");
  expect(place?.box.x).toBeCloseTo(9.1);
  expect(place?.box.y).toBeCloseTo(0.1);
  expect(place?.box.w).toBeCloseTo(0.8);
});

test("no place is offered that only a logo too small to read has room in", () => {
  expect(freePlace({ w: 0.8, h: 0.35 }, { ...FULL, taken })).toBeNull();
  const strip = taken.map((b) => (b.h === 0.9 ? { ...b, y: 0.4, h: 0.75 } : b));
  expect(freePlace({ w: 0.8, h: 0.35 }, { ...FULL, taken: strip })).toBeNull();
});
