// What a save says clears a piece drawn over another does clear it: where one of the two covers the other end to end the
// move named goes the whole way out, and a panel or picture over words is told to go behind them by its line.
import { readFileSync, writeFileSync } from "node:fs";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const shape = (name: string, b: readonly [number, number, number, number], text: string | null, filled = true): GPiece => ({
  kind: "shape",
  name,
  geom: "rect",
  box: box(...b),
  ...(filled ? { fill: { rgb: "DDE3EA" } } : {}),
  ...(text === null ? {} : { body: { paras: [{ runs: [{ text }] }] } }),
});

/** Slide 1 of a deck with `front`, whose line stands above the note's: saved with its line moved under it. */
async function covered(front: GPiece): Promise<{ file: string; text: string; line: string }> {
  const file = written("Trug.pptx", smallDeck("Trug", [{ layout: "Title Only", pieces: [titleOf("Trug"), front, boxOf("Note 3", 3, "Willow soaked")] }]));
  await ao("open", file);
  const path = slidePath(file, 1);
  const lines = readFileSync(path, "utf8").split("\n");
  const at = lines.findIndex((l) => l.includes("} rectangle"));
  const line = lines.splice(at, 1)[0] ?? "";
  lines.splice(lines.findIndex((l) => l.includes("Willow soaked")) + 1, 0, line);
  writeFileSync(path, lines.join("\n"));
  const saved = await ao("save", file);
  expect(saved.exit, saved.text).toBe(0);
  expect(saved.text).toMatch(/in front of text box/u);
  return { file, text: saved.text, line };
}

const MOVE = /in front of text box.*; moving it (up|down|left|right) ([\d.]+) in clears it/u;

it.each([
  ["a card that covers a note end to end", [0.5, 2, 9, 3]],
  ["a card that covers a note but for its left end", [2.5, 2, 9, 3]],
] as const)("%s goes the whole way out", async (_, at) => {
  const { file, text } = await covered(shape("Card 2", at, "Osier"));
  const [, side = "", by = "0"] = MOVE.exec(text) ?? [];
  const [x, y] = [at[0], at[1]];
  const to = { up: [x, y - +by], down: [x, y + +by], left: [x - +by, y], right: [x + +by, y] }[side] ?? [x, y];
  edit(file, 1, /\} rectangle/u, (l) => l.replace(/x [\d.-]+ y [\d.-]+/u, `x ${to[0]?.toFixed(2)} y ${to[1]?.toFixed(2)}`));
  expect((await ao("save", file)).text).not.toMatch(/in front of text box/u);
});

it("a shape with no fill whose words run past its box is told no less than the length the two share", async () => {
  const words = "Osier cut in January and laid out to dry on the north side of the shed until the frost is gone";
  const { text } = await covered(shape("Card 2", [1.2, 2.8, 1.4, 0.25], words, false));
  const [, h = "", , by = ""] = /overlapping it by [\d.]+ × ([\d.]+) in.*?; moving it (up|down) (-?[\d.]+) in clears it/u.exec(text) ?? [];
  expect(Number(h), text).toBeGreaterThan(0);
  expect(Number(by), text).toBeGreaterThanOrEqual(Number(h));
});

it("a panel over a note is told to go behind it by its line, which clears it", async () => {
  const { file, text } = await covered(shape("Panel 2", [0.5, 2, 9, 3], null));
  const [, note = ""] = /, or its line moved above \{(\w+)\}'s draws it behind/u.exec(text) ?? [];
  const path = slidePath(file, 1);
  const lines = readFileSync(path, "utf8").split("\n");
  const [line = ""] = lines.splice(lines.findIndex((l) => l.includes("} rectangle")), 1);
  lines.splice(lines.findIndex((l) => l.startsWith(`{${note}}`)), 0, line);
  writeFileSync(path, lines.join("\n"));
  expect((await ao("save", file)).text).not.toMatch(/in front of text box/u);
});
