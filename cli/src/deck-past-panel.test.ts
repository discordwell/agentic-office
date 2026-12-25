// A box that runs past the edge of the panel it stands on, as a step past its lane's end once its slide was laid out
// anew: the save and the check give the short move back onto the panel, and not the long one off it.
import { writeFileSync } from "node:fs";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, edit } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const panel = (name: string, y: number, fill: string, words?: string): GPiece => ({
  kind: "shape",
  name,
  box: box(1, y, 10, 1.5),
  fill: { rgb: fill },
  ...(words === undefined ? {} : { body: { paras: [{ runs: [{ text: words }] }] } }),
});
const step = (x: number, y: number): GPiece => ({ kind: "shape", name: "Step", box: box(x, y, 1.6, 0.6), fill: { rgb: "1F4E79" }, body: { paras: [{ runs: [{ text: "Weigh all the baskets", color: { rgb: "FFFFFF" }, size: 12 }] }] } });
const deck = (at: readonly [number, number], words?: string): Uint8Array =>
  smallDeck("Orchard", [{ layout: "Title Only", pieces: [titleOf("From tree to store"), panel("Yard", 2, "DDE8F0", words), panel("Store", 3.5, "F0E4D0"), step(...at)] }]);

/** The check's lines on the slide with the step at `at`, against the one with it well inside the first panel. */
async function linesOf(at: readonly [number, number], words?: string): Promise<string[]> {
  const [was, now] = [written("Orchard.pptx", deck([9.2, 2.5], words)), written("Edited.pptx", new Uint8Array())];
  writeFileSync(now, deck(at, words));
  return (await ao("check", now, "--against", was)).text.split("\n").filter((l) => l.startsWith("- slide 1"));
}

it.each<[string, readonly [number, number], RegExp]>([
  ["right", [9.7, 2.5], /it runs 0\.30 in past the edge of the rectangle behind it\. Set its left edge at 9\.40 in, not 9\.70 in\.$/u],
  ["left", [0.8, 2.5], /it runs 0\.20 in past the edge of the rectangle behind it\. Set its left edge at 1\.00 in, not 0\.80 in\.$/u],
  ["top", [5, 1.8], /it runs 0\.20 in past the edge of the rectangle behind it\. Set its top at 2\.00 in, not 1\.80 in\.$/u],
])("ao check gives the move back onto the panel that a box runs past on its %s", async (_, at, line) => {
  expect(await linesOf(at)).toEqual([expect.stringMatching(line)]);
});

it("a save's receipt gives it too", async () => {
  const file = written("Orchard.pptx", deck([9.2, 2.5]));
  expect((await ao("open", file)).exit).toBe(0);
  edit(file, 1, / x 9\.20 y 2\.50 /u, (l) => l.replace(" x 9.20 ", " x 9.70 "));
  expect((await ao("save", file)).text).toMatch(/overlapping it by 1\.30 × 0\.60 in; moving it left 0\.30 in sets it whole on \{[a-z0-9]+\}$/mu);
});

it("a box that only touches a panel, or that runs over one with words of its own, is moved off it", async () => {
  expect(await linesOf([10.8, 2.5])).toEqual([expect.stringMatching(/it runs over the rectangle, 0\.20 × 0\.60 in of it\. Set its left edge at 11\.00 in, not 10\.80 in\.$/u)]);
  expect((await linesOf([9.7, 2.5], "Everything that was picked before noon is weighed in this yard by the foreman")).join("\n")).not.toContain("past the edge of the rectangle");
});
