// A group sized on its line stretches each oval and picture that lies on no other member, as it stretches a
// rectangle: three rings of a diagram shrink with their group and stay inside it, and two photos side by side get
// narrower with theirs and stay apart. Only a member lying on another, a badge on its card, keeps its size.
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

const ring = (name: string, x: number, y: number, fill: string): GPiece => ({
  kind: "shape",
  name,
  box: box(x, y, 3, 3),
  geom: "ellipse",
  fill: { rgb: fill },
});

const RINGS: GPiece = {
  kind: "group",
  name: "rings",
  box: box(2, 2, 5, 4.6),
  children: [ring("reed", 2, 2, "4472C4"), ring("sedge", 4, 2, "ED7D31"), ring("rush", 3, 3.6, "70AD47")],
};

const PAIR: GPiece = {
  kind: "group",
  name: "pair",
  box: box(2, 2.5, 8.4, 3),
  children: [
    { kind: "picture", name: "left", box: box(2, 2.5, 4, 3), media: 0 },
    { kind: "picture", name: "right", box: box(6.4, 2.5, 4, 3), media: 1 },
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

/** The boxes of the slide's lines of `kind`, in the file's order. */
function boxes(file: string, kind: string): Box[] {
  const re = new RegExp(`^ *\\{[a-z0-9]+\\} ${kind}\\b.*? · x ([\\d.]+) y ([\\d.]+) w ([\\d.]+) h ([\\d.]+)`, "u");
  return readFileSync(slidePath(file, 1), "utf8")
    .split("\n")
    .flatMap((l) => {
      const m = re.exec(l);
      if (m === null) return [];
      const [x, y, w, h] = [m[1], m[2], m[3], m[4]].map(Number);
      return [{ x: x ?? 0, y: y ?? 0, w: w ?? 0, h: h ?? 0 }];
    });
}

/** The deck opened and its group's line given the size `to`; the save's text. */
async function sized(file: string, to: string): Promise<string> {
  expect((await ao("open", file)).exit).toBe(0);
  const path = slidePath(file, 1);
  const text = readFileSync(path, "utf8");
  const edited = text.replace(/^(\{[a-z0-9]+\} group "[^"]*" · x [\d.]+ y [\d.]+) w [\d.]+ h [\d.]+/mu, `$1 ${to}`);
  expect(edited).not.toBe(text);
  writeFileSync(path, edited);
  const s = await ao("save", file);
  expect(s.exit).toBe(0);
  return s.text;
}

it("shrinks three rings with their group, each inside the group's box", async () => {
  const file = written("Fen rings.pptx", deck("Fen rings", RINGS));
  await sized(file, "w 3.75 h 3.45");
  const [group] = boxes(file, "group");
  const rings = boxes(file, "oval");
  expect(rings.map((r) => [r.w, r.h])).toEqual([
    [2.25, 2.25],
    [2.25, 2.25],
    [2.25, 2.25],
  ]);
  expect(rings.map((r) => [r.x, r.y])).toEqual([
    [2, 2],
    [3.5, 2],
    [2.75, 3.2],
  ]);
  for (const r of rings) {
    expect(r.x + r.w).toBeLessThanOrEqual((group?.x ?? 0) + (group?.w ?? 0) + 0.005);
    expect(r.y + r.h).toBeLessThanOrEqual((group?.y ?? 0) + (group?.h ?? 0) + 0.005);
  }
});

it("narrows two photos with their group, neither over the other", async () => {
  const file = written("Fen photos.pptx", deck("Fen photos", PAIR));
  const text = await sized(file, "w 6.72 h 3.00");
  const [left, right] = boxes(file, "picture");
  expect([left?.w, right?.w]).toEqual([3.2, 3.2]);
  expect(left?.x).toBe(2);
  expect(right?.x).toBeGreaterThanOrEqual((left?.x ?? 0) + (left?.w ?? 0));
  expect(text).not.toMatch(/overlapping/u);
});
