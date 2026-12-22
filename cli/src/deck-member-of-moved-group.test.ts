// A group moved on its line in the same save as a line of one of its members: a member whose line changes only its
// size goes with the group in x and in y, a picture as a shape, and one whose line changes its x or its y stands at
// the x and y that line has.
import { readFileSync, writeFileSync } from "node:fs";
import { box, writePptx, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const GROUP: GPiece = {
  kind: "group",
  name: "bench",
  box: box(2, 2, 7, 3),
  children: [
    { kind: "shape", name: "plank", box: box(2, 2, 3, 3), geom: "roundRect", fill: { rgb: "4472C4" } },
    { kind: "picture", name: "photo", box: box(5, 2, 4, 3), media: 0 },
  ],
};

async function bench(): Promise<string> {
  const file = written(
    "Bench.pptx",
    writePptx({
      title: "Bench",
      theme: {
        name: "Office",
        colors: {
          ...{ dk1: "000000", lt1: "FFFFFF", dk2: "44546A", lt2: "E7E6E6", accent1: "4472C4", accent2: "ED7D31" },
          ...{ accent3: "A5A5A5", accent4: "FFC000", accent5: "5B9BD5", accent6: "70AD47", hlink: "0563C1", folHlink: "954F72" },
        },
        major: "Calibri Light",
        minor: "Calibri",
      },
      sectionTitleSize: 40,
      slides: [
        {
          layout: "Title Only",
          pieces: [
            { kind: "shape", name: "Title 1", ph: { type: "title", idx: 0 }, body: { paras: [{ runs: [{ text: "The bench" }] }] } },
            GROUP,
          ],
        },
      ],
      charts: [],
      media: [{ w: 400, h: 300, bands: ["2E6F9E", "9EC3DD"] }],
    }),
  );
  expect((await ao("open", file)).exit).toBe(0);
  return file;
}

const BOX = / · x ([\d.]+) y ([\d.]+) w ([\d.]+) h ([\d.]+)/u;
const boxOf = (file: string, kind: string): number[] =>
  (readFileSync(slidePath(file, 1), "utf8").split("\n").find((l) => l.includes(`} ${kind}`)) ?? "").match(BOX)?.slice(1).map(Number) ?? [];

/** The lines of the kinds given another box, then the save. */
async function placed(file: string, to: Readonly<Record<string, string>>): Promise<{ exit: number; text: string }> {
  const path = slidePath(file, 1);
  const lines = readFileSync(path, "utf8").split("\n").map((l) => {
    const kind = Object.keys(to).find((k) => l.includes(`} ${k}`));
    return kind === undefined ? l : l.replace(BOX, ` · ${to[kind] ?? ""}`);
  });
  writeFileSync(path, lines.join("\n"));
  return ao("save", file);
}

const MOVED = "x 3.10 y 2.80 w 7.00 h 3.00";

describe("a member's line changed in the save that moves its group", () => {
  it.each([
    ["picture", "x 5.00 y 2.00 w 2.00 h 1.50", [6.1, 2.8, 2, 1.5]],
    ["rounded rectangle", "x 2.00 y 2.00 w 1.50 h 1.00", [3.1, 2.8, 1.5, 1]],
  ])("goes with the group where only its size is another: a %s", async (kind, line, at) => {
    const file = await bench();
    const s = await placed(file, { group: MOVED, [kind]: line });
    expect(s.exit, s.text).toBe(0);
    expect(boxOf(file, kind)).toEqual(at);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it.each([
    ["picture", "x 5.40 y 2.00 w 4.00 h 3.00", [5.4, 2, 4, 3]],
    ["picture", "x 5.00 y 2.60 w 2.00 h 1.50", [5, 2.6, 2, 1.5]],
    ["rounded rectangle", "x 2.40 y 2.00 w 3.00 h 3.00", [2.4, 2, 3, 3]],
  ])("stands where its line says where its place is another: a %s at %s", async (kind, line, at) => {
    const file = await bench();
    const s = await placed(file, { group: MOVED, [kind]: line });
    expect(s.exit, s.text).toBe(0);
    expect(boxOf(file, kind)).toEqual(at);
    expect(s.text).toContain(`moved to x ${at[0]?.toFixed(2)} y ${at[1]?.toFixed(2)}`);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("grows the moved group around a member whose line puts it past the group, and says so", async () => {
    const file = await bench();
    const s = await placed(file, { group: MOVED, picture: "x 5.40 y 2.00 w 4.00 h 3.00" });
    expect(boxOf(file, "group")).toEqual([3.1, 2, 7, 3.8]);
    expect(s.text).toContain("moved to x 3.10 y 2.80, and grown to x 3.10 y 2.00 w 7.00 h 3.80, as a member's own line puts it past that");
  });

  it("keeps a picture's place where only its size is another and its group stays", async () => {
    const file = await bench();
    const s = await placed(file, { picture: "x 5.00 y 2.00 w 2.00 h 1.50" });
    expect(s.exit, s.text).toBe(0);
    expect(boxOf(file, "picture")).toEqual([5, 2, 2, 1.5]);
  });
});
