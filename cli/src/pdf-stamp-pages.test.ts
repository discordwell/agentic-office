// A stamp on pages as other tools draw them: drawn in the page's own space whatever graphics state or marked content
// the page's content leaves open, refused where its own "q" would change how the page draws; set half an inch from the
// top or the foot, at the side of the text block; written in two streams of ao's own, which a change rewrites and the
// last stamp's removal takes out with the font ao added; and a receipt that calls unchanged only the pages that are.
import { readFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import {
  addLines,
  editNotes,
  pages,
  sections,
  stampLinesOf,
  type Box,
} from "./testing/stamp-pages.ts";

afterEach(removeCopies);

/** Half an inch, a stamp's place from the top or the foot; an inch, from the side of a page with no text. */
const PLACE = 36;
const SIDE = 72;
const CLEAR = 6;

/** Body lines that start at 72 pt, and a reference at the foot that ends at 540 pt: 9 pt Helvetica at baseline 30. */
const FOOT_W = (8 * 556 + 278) * 0.009;
const FOOTER: Box = [540 - FOOT_W, 30 - 0.019 * 9, 540, 30 + 0.703 * 9];
const body = (k: number): string =>
  [
    ...[700, 686].map((y) => `BT /F1 11 Tf 72 ${y} Td (Survey record ${k}, line at ${y}.) Tj ET`),
    `BT /F1 9 Tf ${540 - FOOT_W} 30 Td (2026 0417) Tj ET`,
  ].join("\n");

const gap = (a: Box, b: Box): number =>
  Math.hypot(Math.max(0, b[0] - a[2], a[0] - b[2]), Math.max(0, b[1] - a[3], a[1] - b[3]));

const save = async (file: string) => runAo(["save", file], {});

it("draws a stamp at its own size on a page whose content leaves its drawing scaled", async () => {
  const file = written(
    "Scaled.pdf",
    pages([
      "q 2 0 0 2 0 0 cm q 1 0 0 1 10 10 cm BT /F1 6 Tf 20 300 Td (Survey sheet drawn at twice its size) Tj ET",
    ]),
  );
  await runAo(["open", file], {});
  addLines(file, ["stamp on page 1, bottom right: KV-0101"]);
  const said = await save(file);
  expect(said.exit).toBe(0);
  expect(said.text).not.toContain("does not read it back");
  await runAo(["open", file], {});
  expect(stampLinesOf(file)).toEqual(["stamp on page 1, bottom right, 10 pt: KV-0101"]);
});

it("draws a stamp outside a marked-content sequence the page's content leaves open", async () => {
  const file = written(
    "Unended.pdf",
    pages(["/P <</MCID 0>> BDC BT /F1 12 Tf 72 700 Td (A paragraph left open) Tj ET"]),
  );
  await runAo(["open", file], {});
  addLines(file, ["stamp on page 1, bottom right: KV-0102"]);
  expect((await save(file)).exit).toBe(0);
  await runAo(["open", file], {});
  expect(stampLinesOf(file)).toEqual(["stamp on page 1, bottom right, 10 pt: KV-0102"]);
});

it("refuses a stamp on a page whose content restores a state it never saved, and leaves the file as it was", async () => {
  const file = written(
    "Restored.pdf",
    pages(["2 0 0 2 0 0 cm Q BT /F1 12 Tf 36 300 Td (Restored once too often) Tj ET"]),
  );
  await runAo(["open", file], {});
  const before = readFileSync(file);
  addLines(file, ["stamp on page 1, bottom right: KV-0103"]);
  const said = await save(file);
  expect(said.exit).toBe(1);
  expect(said.text).toMatch(/page 1's content restores a graphics state it never saved/u);
  expect(readFileSync(file).equals(before)).toBe(true);
});

it("sets a stamp half an inch from the top or the foot, at the side of the text block, moved only as the room needs", async () => {
  const file = written("Survey.pdf", pages([body(1)]));
  const empty = written("Empty.pdf", pages(["0.9 g 200 400 80 80 re f"]));
  for (const f of [file, empty]) await runAo(["open", f], {});
  addLines(file, [
    "stamp on page 1, top left: KV-LEFT",
    "stamp on page 1, bottom left: KV-FOOT",
    "stamp on page 1, bottom right: KV-RIGHT",
  ]);
  addLines(empty, ["stamp on page 1, bottom right: KV-BLANK"]);
  for (const f of [file, empty]) expect((await save(f)).exit).toBe(0);
  const box = (text: string): Box =>
    [...sections(file), ...sections(empty)].find((s) => s.text === text)?.box ?? [0, 0, 0, 0];
  const near = (a: number, b: number, within = 1): boolean => Math.abs(a - b) <= within;
  const [left, foot, right, blank] = ["KV-LEFT", "KV-FOOT", "KV-RIGHT", "KV-BLANK"].map(box);
  // In user space, y up: a top stamp's box ends half an inch below the top, a foot stamp's starts half an inch up.
  expect([near(left?.[0] ?? 0, 72), near(left?.[3] ?? 0, 792 - PLACE, 0.01)]).toEqual([true, true]);
  expect([near(foot?.[0] ?? 0, 72), near(foot?.[1] ?? 0, PLACE, 0.01)]).toEqual([true, true]);
  // The reference at the foot's right is in its way: it moves up, as far as 6 pt clear of it and no farther.
  const r = right ?? [0, 0, 0, 0];
  expect(near(r[2], 540)).toBe(true);
  expect(r[1]).toBeGreaterThan(PLACE);
  expect(gap(r, FOOTER)).toBeGreaterThanOrEqual(CLEAR - 0.25);
  expect(gap(r, FOOTER)).toBeLessThan(CLEAR + 1.25);
  // A page with no text: an inch from the side.
  expect([near(blank?.[2] ?? 0, 612 - SIDE, 0.01), near(blank?.[1] ?? 0, PLACE, 0.01)]).toEqual([
    true,
    true,
  ]);
});

/** The refs of the last /Contents array the file's bytes hold. */
const contentsOf = (file: string): string[] =>
  [...readFileSync(file, "latin1").matchAll(/\/Contents\s*\[([^\]]*)\]/gu)]
    .at(-1)?.[1]
    ?.match(/\d+ \d+ R/gu) ?? [];

it("rewrites its own two streams when a stamp changes, and leaves the page as it was when the last stamp goes", async () => {
  const file = written("Plain.pdf", pages([body(1)]));
  await runAo(["open", file], {});
  addLines(file, ["stamp on page 1, top right: KV-0201", "stamp on page 1, bottom left: KV-0204"]);
  expect((await save(file)).exit).toBe(0);
  // One font added for both.
  expect(readFileSync(file, "latin1")).not.toContain("/AOHelv1");
  editNotes(file, (lines) => lines.map((l) => l.replace(": KV-0201", ": KV-0202")));
  const changed = await save(file);
  expect(changed.text).toContain("with the file written whole");
  // The page's own stream between ao's "q" and the stream that draws the stamp.
  expect(contentsOf(file)).toHaveLength(3);
  expect(contentsOf(file)).toContain("4 0 R");
  editNotes(file, (lines) => lines.filter((l) => !l.startsWith("stamp ")));
  expect((await save(file)).exit).toBe(0);
  const bytes = readFileSync(file, "latin1");
  expect(bytes).toMatch(/\/Contents 4 0 R\b/u);
  expect(bytes).not.toContain("AOStamp");
  expect(bytes).not.toContain("AOHelv");
});

it("names as unchanged only the content of the pages no stamp was printed on", async () => {
  const file = written("Three.pdf", pages([body(1), body(2), body(3)]));
  await runAo(["open", file], {});
  addLines(file, ["stamp on page 1, top left: KV-0301"]);
  const said = await save(file);
  expect(said.exit).toBe(0);
  expect(said.text).toContain("Proven unchanged: the content of pages 2-3");
  expect(said.text).not.toContain("the pages' content");
});
