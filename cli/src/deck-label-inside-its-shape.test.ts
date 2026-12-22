// A label of one line whose letters stay inside its shape, a letter in a small circle or a figure on a thin bar, is
// drawn whole, though the blank over and under its letters is taller than the shape's text area: it gets no ⚑. One
// whose letters pass the outline keeps it.
import { afterEach, expect, it } from "vitest";
import { ao, edit } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";

afterEach(removeCopies);

const mark = (x: number, r: number, size: number, words: string): string =>
  `  <circle cx="${x}" cy="40" r="${r}" fill="accent1"/>\n  <text x="${x}" y="${40 + 0.35 * size}" font-size="${size}" text-anchor="middle" fill="white">${words}</text>`;
const bar = (x: number, h: number, size: number, words: string): string =>
  `  <rect x="${x}" y="100" width="60" height="${h}" fill="accent1"/>\n  <text x="${x + 30}" y="${100 + h / 2 + 0.35 * size}" font-size="${size}" text-anchor="middle" fill="white">${words}</text>`;

const newBerths = async (...shapes: readonly string[]): ReturnType<typeof newDeck> =>
  newDeck(
    ['# slide · layout "Title Only"', "title: Berths", 'drawing "Berths" · x 1.00 y 2.00 w 8.00 h 4.00', ...shapes, "  alt: Berths"].join("\n"),
  );
const newFlags = (saved: string): string[] => {
  const told = saved.split("\n");
  const again = told.findIndex((l) => l.startsWith("Faults new since"));
  return told.slice(0, again < 0 ? told.length : again).filter((l) => l.includes("overflow") && l.includes("⚑"));
};

it("gets no ⚑ where its letters stay inside", async () => {
  const { saved } = await newBerths(mark(40, 9, 12, "B"), mark(140, 12, 16, "E"), mark(240, 18, 24, "7"), bar(300, 14, 12, "12"), bar(400, 26, 24, "16"));
  expect(newFlags(saved)).toEqual([]);
});

it("gets its ⚑ where a larger size takes them past the outline", async () => {
  const { file, saved } = await newBerths(mark(40, 9, 12, "B"), bar(300, 14, 12, "12"));
  expect(newFlags(saved)).toEqual([]);
  edit(file, 2, / oval · /u, (l) => l.replace("text 12 pt", "text 22 pt"));
  edit(file, 2, / rectangle · /u, (l) => l.replace("text 12 pt", "text 22 pt"));
  const flags = newFlags((await ao("save", file)).text);
  expect(flags).toHaveLength(2);
  expect(flags[0]).toMatch(/ oval: ⚑ overflows by 0\.\d\d in/u);
  expect(flags[1]).toMatch(/ rectangle: ⚑ overflows by 0\.\d\d in/u);
});
