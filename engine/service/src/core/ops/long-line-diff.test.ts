// A save holds every line of its document against the line it was, and nearly all are as they were: such a line is
// told by one look at each of its words. Held word against word as a changed one is, those of a long document took most
// of the save's time.
import { expect, it } from "vitest";
import { wordDiff } from "./diff.ts";

const WORDS = ["quay", "moored", "tide", "lantern", "harbour’s", "north–south", "rope", "at", "of", "seven"];
const line = (n: number, from: number): string =>
  Array.from({ length: n }, (_, i) => WORDS[(from + i * 7 + (i >> 3)) % WORDS.length]).join(" ");

it("holds 4,000 lines of 100 words that nobody changed against themselves in well under a second a thousand", () => {
  const lines = Array.from({ length: 4_000 }, (_, k) => line(100, k));
  const started = performance.now();
  const changed = lines.filter((l) => wordDiff(l, 0, l, false).regions.length > 0);
  const ms = performance.now() - started;
  expect(changed).toEqual([]);
  expect(ms).toBeLessThan(4_000);
});

it("finds one word changed in a line of 600", () => {
  const was = line(600, 0);
  const now = was.replace(/^((?:\S+ ){400})\S+/u, "$1dredged");
  expect(wordDiff(was, 0, now, false).regions.map((r) => r.text)).toEqual(["dredged"]);
});
