// Strokes that close no box are no place to write in: a north arrow's head, a door's swing, a triangle or a ring on a
// drawing with no form fields is listed in fields.md as nothing. A box drawn in one path, with square or round corners,
// and a small circle to tick are.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { letterPage } from "./testing/pdf-written.ts";

afterEach(removeCopies);

/** The places fields.md lists for a page that draws `strokes` after its words, without their anchors. */
async function places(words: string, strokes: readonly string[]): Promise<string[]> {
  const file = written(
    "Gangway.pdf",
    letterPage([`0 g BT /F1 9 Tf 72 600 Td (${words}) Tj ET`, "0 0 0 RG 0.8 w", ...strokes]),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const fields = readFileSync(join(`${file}.ao`, "fields.md"), "utf8").split("\n");
  return fields.filter((l) => l.startsWith("{")).map((l) => l.replace(/^\{[^}]*\}\s*/u, "").trim());
}

/** A circle of radius `r` about (x, y), as four curves. */
function circle(x: number, y: number, r: number): string {
  const k = 0.5523 * r;
  return [
    `${x + r} ${y} m`,
    `${x + r} ${y + k} ${x + k} ${y + r} ${x} ${y + r} c`,
    `${x - k} ${y + r} ${x - r} ${y + k} ${x - r} ${y} c`,
    `${x - r} ${y - k} ${x - k} ${y - r} ${x} ${y - r} c`,
    `${x + k} ${y - r} ${x + r} ${y - k} ${x + r} ${y} c h S`,
  ].join(" ");
}

describe("strokes that close no box", () => {
  it.each([
    ["an arrow of three strokes", ["300 500 m 300 560 l S", "290 540 m 300 560 l S", "300 560 m 310 540 l S"]],
    ["an arrow's head in one path", ["290 540 m 300 560 l 310 540 l S"]],
    ["a triangle", ["290 540 m 300 560 l 310 540 l h S"]],
    ["a door and its swing", ["200 500 m 230 500 l 230 516.6 216.6 530 200 530 c S"]],
    ["two walls that meet", ["200 500 m 280 500 l 280 560 l S"]],
    ["a ring round a room's number", [circle(300, 540, 14)]],
  ])("lists no place at %s", async (_, strokes) => {
    expect(await places("Level 2, landing stage", strokes)).toEqual([]);
  });
});

it("lists no place at a box too low for a line of the smallest text an answer is set in", async () => {
  expect(await places("Marlinspike", ["160 600 m 300 600 l 300 607 l 160 607 l h S"])).toEqual([]);
});

describe("a box drawn in one path", () => {
  it.each([
    ["with square corners", ["160 594 m 300 594 l 300 612 l 160 612 l h S"], "printed box"],
    ["with no closing step", ["160 594 m 300 594 l 300 612 l 160 612 l 160 594 l S"], "printed box"],
    [
      "with round corners",
      [
        "164 594 m 296 594 l 298.2 594 300 595.8 300 598 c 300 608 l 300 610.2 298.2 612 296 612 c 164 612 l 161.8 612 160 610.2 160 608 c 160 598 l 160 595.8 161.8 594 164 594 c h S",
      ],
      "printed box",
    ],
    ["as a small circle to tick", [circle(160, 603, 5)], "printed square"],
  ])("%s stays a place", async (_, strokes, kind) => {
    const got = await places("Bosun on watch", strokes);
    expect(got).toHaveLength(1);
    expect(got[0]).toContain("Bosun on watch");
    expect(got[0]).toContain(kind);
  });
});
