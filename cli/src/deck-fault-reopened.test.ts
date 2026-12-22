// A deck closed and opened again by the same work goes on from what that work left: a fault its saves made is still
// named as new by a later save, not taken for one the deck came with, and one handed over before the first close holds
// no later close. In another session, or once the file was changed outside ao, the open starts anew.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it, vi } from "vitest";
import { ao, edit } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(() => {
  vi.unstubAllEnvs();
  removeCopies();
});

const LONG = "The ferry carried fewer lorries than the winter before, and the quay stood empty on most Mondays";
const quay = (upper: string): Uint8Array =>
  smallDeck("Quay", [
    { layout: "Title Only", pieces: [titleOf("Lorries"), boxOf("Upper", 2, upper), boxOf("Lower", 5, "Counted at the gate")] },
  ]);
const OVERFLOW = / rectangle: ⚑ overflows by | text box: ⚑ overflows by /u;
const NONE = "No fault new since ao open is left in the file.";

/** A deck whose upper box this work made too full, closed over the one hand-over of that. */
async function leftFull(): Promise<string> {
  const file = written("Quay.pptx", quay("Lorries by month"));
  await ao("open", file);
  edit(file, 1, /Lorries by month$/u, (l) => l.replace("Lorries by month", `${LONG}, ${LONG}`));
  await ao("save", file);
  expect((await ao("close", file)).exit).toBe(1);
  expect((await ao("close", file)).exit).toBe(0);
  return file;
}
/** What a save of one more change elsewhere on the slide says, the deck opened again. */
async function savedAgain(file: string, was = "at the gate", now = "at the north gate"): Promise<string> {
  await ao("open", file);
  edit(file, 1, new RegExp(`${was}$`, "u"), (l) => l.replace(was, now));
  const saved = await ao("save", file);
  expect(saved.exit).toBe(0);
  return saved.text;
}

describe("a deck opened again after its close", () => {
  it("has a fault this work left named by the next save, and closes at once, as it was handed over before", async () => {
    const file = await leftFull();
    const text = await savedAgain(file);
    expect(text).not.toContain(NONE);
    expect(text.split("\n").at(-1)).toMatch(OVERFLOW);
    expect((await ao("close", file)).exit).toBe(0);
  });

  it("has a fault it came with named by none, however often it is opened", async () => {
    const file = written("Quay.pptx", quay(`${LONG}, ${LONG}`));
    expect((await savedAgain(file)).split("\n").at(-1)).toBe(NONE);
    expect((await ao("close", file)).exit).toBe(0);
    expect((await savedAgain(file, "north gate", "south gate")).split("\n").at(-1)).toBe(NONE);
  });

  it("starts anew in another session", async () => {
    vi.stubEnv("CLAUDE_CODE_SESSION_ID", "first");
    const file = await leftFull();
    vi.stubEnv("CLAUDE_CODE_SESSION_ID", "second");
    expect((await savedAgain(file)).split("\n").at(-1)).toBe(NONE);
  });

  it("starts anew once the file was changed outside ao", async () => {
    const file = await leftFull();
    const [mine, other] = [readFileSync(file), quay(`${LONG}, ${LONG}, ${LONG}`)];
    writeFileSync(file, other);
    expect(mine.equals(other)).toBe(false);
    expect((await savedAgain(file)).split("\n").at(-1)).toBe(NONE);
  });
});
