// A save that runs long says so before its receipt, and how far it is: on the command line as it goes, and over MCP.
// A quick one says nothing but its receipt.
import { readFileSync, writeFileSync } from "node:fs";
import { heard } from "@agentic-office/service/ao";
import { afterEach, expect, it, vi } from "vitest";
import { aoServer } from "./mcp.ts";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(() => {
  vi.restoreAllMocks();
  removeCopies();
});

/** Every reading of the clock is `times` as long after the first as it is. */
function clock(times: number): void {
  const real = performance.now.bind(performance);
  const from = real();
  vi.spyOn(performance, "now").mockImplementation(() => from + (real() - from) * times);
}

const SLIDES = 6;

/** A deck with three new text boxes typed on each slide, to save. */
async function typed(): Promise<string> {
  const slides = Array.from({ length: SLIDES }, (_, k) => ({ layout: "Title Only" as const, pieces: [titleOf(`Pan ${k + 1}`)] }));
  const file = written("saltworks.pptx", smallDeck("Saltworks", slides));
  expect((await ao("open", file)).exit).toBe(0);
  for (let n = 1; n <= SLIDES; n++) {
    const boxes = [1, 2, 3].map((k) => `text box · x ${k * 3}.00 y 3.00 w 2.50 h 0.40: Rake ${n}.${k}\n`);
    writeFileSync(slidePath(file, n), `${readFileSync(slidePath(file, n), "utf8").trimEnd()}\n${boxes.join("")}`);
  }
  return file;
}

/** No beginning of an answer: "Still saving" begins that of a save that goes on after its call. */
const FAR = /^\d+ s: the deck is being saved, \d+ of 18 changes made, none in the file yet\.$/u;

it("says on the command line how far a long save is, and nothing of a quick one", async () => {
  const [quick, long]: string[][] = [[], []];
  const [first, second] = [await typed(), await typed()];
  await heard((line) => quick?.push(line), () => ao("save", first));
  clock(1000);
  const saved = await heard((line) => long?.push(line), () => ao("save", second));
  expect(saved.text).toContain("Saved saltworks.pptx: 18 changes written.");
  expect(quick).toEqual([]);
  expect(long?.filter((line) => FAR.test(line)).length).toBeGreaterThan(0);
});

it("tells the call's client over MCP", async () => {
  const file = await typed();
  const told: string[] = [];
  clock(1000);
  await aoServer({ PATH: "" }).service.call("save", { path: file }, (line) => void told.push(line));
  expect(told.filter((line) => FAR.test(line)).length).toBeGreaterThan(0);
});
