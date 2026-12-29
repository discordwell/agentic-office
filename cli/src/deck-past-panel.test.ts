// A box that runs past the edge of the panel it stands on, as a step past its lane's end once its slide was laid out
// anew: the save gives the short move back onto the panel, and not the long one off it.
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

it("a save's receipt gives the move back onto the panel that a box runs past", async () => {
  const file = written("Orchard.pptx", deck([9.2, 2.5]));
  expect((await ao("open", file)).exit).toBe(0);
  edit(file, 1, / x 9\.20 y 2\.50 /u, (l) => l.replace(" x 9.20 ", " x 9.70 "));
  expect((await ao("save", file)).text).toMatch(/overlapping it by 1\.30 × 0\.60 in; moving it left 0\.30 in sets it whole on \{[a-z0-9]+\}$/mu);
});
