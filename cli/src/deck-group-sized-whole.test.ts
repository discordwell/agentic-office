// A group sized on its line scales every member with it, as a presentation program does when a group's handle is
// dragged: each member's place and size, across and down, is its old one times the group's change. So a picture on
// its frame stays inside the frame, and marks along a bar stay apart and in their order, whether the group shrinks,
// grows or is stretched one way.
import { readFileSync, writeFileSync } from "node:fs";
import { box, writePptx, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

interface Box {
  readonly x: number;
  readonly y: number;
  readonly w: number;
  readonly h: number;
}

const oval = (name: string, x: number, y: number, w: number, h: number, fill: string): GPiece => ({
  kind: "shape",
  name,
  box: box(x, y, w, h),
  geom: "ellipse",
  fill: { rgb: fill },
});

const plate = (name: string, x: number, y: number, w: number, h: number): GPiece => ({
  kind: "shape",
  name,
  box: box(x, y, w, h),
  geom: "rect",
  fill: { rgb: "E7E6E6" },
});

const RINGS: GPiece = {
  kind: "group",
  name: "rings",
  box: box(2, 2, 5, 4.6),
  children: [
    oval("reed", 2, 2, 3, 3, "4472C4"),
    oval("sedge", 4, 2, 3, 3, "ED7D31"),
    oval("rush", 3, 3.6, 3, 3, "70AD47"),
  ],
};

const PAIR: GPiece = {
  kind: "group",
  name: "pair",
  box: box(2, 2, 8.4, 3),
  children: [
    { kind: "picture", name: "left", box: box(2, 2, 4, 3), media: 0 },
    { kind: "picture", name: "right", box: box(6.4, 2, 4, 3), media: 1 },
  ],
};

/** A picture a little smaller than the frame it lies on. */
const FRAMED: GPiece = {
  kind: "group",
  name: "framed",
  box: box(4, 1, 2.5, 5),
  children: [
    plate("frame", 4, 1, 2.5, 5),
    { kind: "picture", name: "screen", box: box(4.15, 1.3, 2.2, 4.4), media: 0 },
  ],
};

/** Four round marks along a bar, the outer two near its ends. */
const BAR: GPiece = {
  kind: "group",
  name: "bar",
  box: box(1.5, 3, 10, 1.2),
  children: [
    plate("rail", 1.5, 3, 10, 1.2),
    oval("first", 2, 3.2, 1.6, 0.8, "4472C4"),
    oval("second", 4.5, 3.2, 1.6, 0.8, "ED7D31"),
    oval("third", 7, 3.2, 1.6, 0.8, "70AD47"),
    oval("fourth", 9.5, 3.2, 1.6, 0.8, "FFC000"),
  ],
};

const deck = (title: string, group: GPiece): Uint8Array =>
  writePptx({
    title,
    theme: {
      name: "Office",
      colors: {
        dk1: "000000",
        lt1: "FFFFFF",
        dk2: "44546A",
        lt2: "E7E6E6",
        accent1: "4472C4",
        accent2: "ED7D31",
        accent3: "A5A5A5",
        accent4: "FFC000",
        accent5: "5B9BD5",
        accent6: "70AD47",
        hlink: "0563C1",
        folHlink: "954F72",
      },
      major: "Calibri Light",
      minor: "Calibri",
    },
    sectionTitleSize: 40,
    slides: [
      {
        layout: "Title Only",
        pieces: [
          {
            kind: "shape",
            name: "Title 1",
            ph: { type: "title", idx: 0 },
            body: { paras: [{ runs: [{ text: title }] }] },
          },
          group,
        ],
      },
    ],
    charts: [],
    media: [
      { w: 400, h: 300, bands: ["2E6F9E", "9EC3DD"] },
      { w: 400, h: 300, bands: ["7A4E2D", "D9B38C"] },
    ],
  });

const PLACE = / · x ([\d.]+) y ([\d.]+) w ([\d.]+) h ([\d.]+)/u;

/** The boxes on the slide's lines that `line` matches, in the file's order. */
function boxes(file: string, line: RegExp): Box[] {
  return readFileSync(slidePath(file, 1), "utf8")
    .split("\n")
    .filter((l) => line.test(l))
    .flatMap((l) => {
      const m = PLACE.exec(l);
      if (m === null) return [];
      const [x, y, w, h] = [m[1], m[2], m[3], m[4]].map(Number);
      return [{ x: x ?? 0, y: y ?? 0, w: w ?? 0, h: h ?? 0 }];
    });
}

const GROUP = /^\{[a-z0-9]+\} group /u;
const MEMBER = /^ {2}\{[a-z0-9]+\} /u;

interface Sized {
  readonly group: Box;
  readonly before: readonly Box[];
  readonly after: readonly Box[];
  readonly text: string;
}

/** The deck opened and its group's line given the size `to`: the members' boxes either side of the save. */
async function sized(file: string, to: string): Promise<Sized> {
  expect((await ao("open", file)).exit).toBe(0);
  const path = slidePath(file, 1);
  const [group] = boxes(file, GROUP);
  const before = boxes(file, MEMBER);
  const text = readFileSync(path, "utf8");
  const edited = text.replace(/^(\{[a-z0-9]+\} group "[^"]*" · x [\d.]+ y [\d.]+) w [\d.]+ h [\d.]+/mu, `$1 ${to}`);
  expect(edited).not.toBe(text);
  writeFileSync(path, edited);
  const s = await ao("save", file);
  expect(s.exit).toBe(0);
  return { group: group ?? { x: 0, y: 0, w: 1, h: 1 }, before, after: boxes(file, MEMBER), text: s.text };
}

/** `before` with the group's change of `by` across and `down` its height: what each member's line should read. */
const scaled = (s: Sized, by: number, down: number): Box[] =>
  s.before.map((b) => ({
    x: s.group.x + (b.x - s.group.x) * by,
    y: s.group.y + (b.y - s.group.y) * down,
    w: b.w * by,
    h: b.h * down,
  }));

/** Every side of every member is where the group's change puts it, to the hundredth of an inch a line prints. */
function expectScaled(s: Sized, by: number, down: number): void {
  const want = scaled(s, by, down);
  expect(s.after).toHaveLength(want.length);
  for (const [k, b] of s.after.entries()) {
    for (const side of ["x", "y", "w", "h"] as const) {
      expect(Math.abs(b[side] - (want[k]?.[side] ?? Number.NaN)), `member ${k + 1} ${side}`).toBeLessThan(0.011);
    }
  }
}

it("grows three rings with their group, each as much wider and taller as the group", async () => {
  const s = await sized(written("Mere rings.pptx", deck("Mere rings", RINGS)), "w 6.50 h 5.98");
  expect(s.after).toEqual([
    { x: 2, y: 2, w: 3.9, h: 3.9 },
    { x: 4.6, y: 2, w: 3.9, h: 3.9 },
    { x: 3.3, y: 4.08, w: 3.9, h: 3.9 },
  ]);
});

it("makes two photos taller with their group and no wider", async () => {
  const s = await sized(written("Mere photos.pptx", deck("Mere photos", PAIR)), "w 8.40 h 3.90");
  expect(s.after).toEqual([
    { x: 2, y: 2, w: 4, h: 3.9 },
    { x: 6.4, y: 2, w: 4, h: 3.9 },
  ]);
});

it("shrinks a picture with the frame it lies on, so it stays inside the frame", async () => {
  const s = await sized(written("Mere frame.pptx", deck("Mere frame", FRAMED)), "w 2.00 h 4.00");
  expect(s.after).toEqual([
    { x: 4, y: 1, w: 2, h: 4 },
    { x: 4.12, y: 1.24, w: 1.76, h: 3.52 },
  ]);
});

it("grows a picture with the frame it lies on, as far from the frame's edges in proportion", async () => {
  const s = await sized(written("Mere frame.pptx", deck("Mere frame", FRAMED)), "w 3.00 h 6.00");
  expect(s.after).toEqual([
    { x: 4, y: 1, w: 3, h: 6 },
    { x: 4.18, y: 1.36, w: 2.64, h: 5.28 },
  ]);
});

it("narrows the marks along a bar with the bar, in their order and apart, their height as it was", async () => {
  const s = await sized(written("Mere bar.pptx", deck("Mere bar", BAR)), "w 6.00 h 1.20");
  expectScaled(s, 0.6, 1);
  const marks = s.after.slice(1);
  expect(marks.map((m) => [m.w, m.h])).toEqual([
    [0.96, 0.8],
    [0.96, 0.8],
    [0.96, 0.8],
    [0.96, 0.8],
  ]);
  for (const [k, m] of marks.entries()) {
    const next = marks[k + 1];
    if (next !== undefined) expect(next.x).toBeGreaterThanOrEqual(m.x + m.w);
  }
});

it("places every member of each group where the group's change puts it, grown, shrunk or stretched one way", async () => {
  for (const [group, to, by, down] of [
    [RINGS, "w 3.75 h 3.45", 0.75, 0.75],
    [RINGS, "w 5.00 h 5.98", 1, 1.3],
    [PAIR, "w 10.08 h 3.60", 1.2, 1.2],
    [FRAMED, "w 2.50 h 3.50", 1, 0.7],
    [BAR, "w 11.00 h 1.56", 1.1, 1.3],
  ] as const) {
    const s = await sized(written("Mere groups.pptx", deck("Mere groups", group)), to);
    expectScaled(s, by, down);
    removeCopies();
  }
});
