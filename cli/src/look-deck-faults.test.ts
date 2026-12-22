// ao look of a deck says beside the drawings what ao check would find wrong on the slides, and nothing that stood there
// when the deck was opened. The drawing is canned.
import { writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { checkLines } from "./testing/check-lines.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { keptCopy } from "./testing/kept-copy.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(() => {
  removeCanned();
  removeCopies();
});

const deck = (...pieces: GPiece[]): Uint8Array => smallDeck("Ferry", [{ layout: "Title Only", pieces: [titleOf("Fares"), ...pieces] }]);
const WORDS = boxOf("Note", 3, "Tickets are sold on board", { size: 20 });
const ARROW: GPiece = { kind: "connector", name: "Line", box: box(2, 2.4, 0, 1.6) };
const ASKS = boxOf("Asks", 5, "Your text here", { size: 20 });
const CROSSED = '- slide 1: an arrow runs through the words "Tickets are sold on board". Move the arrow or the words.';

const drawing = drawnPdf([[words(80, 60, "Fares", "F 20", 540)]], [960, 540]);
const notes = (text: string): string[] => text.split("\n").filter((l) => l.startsWith("- slide 1"));

describe("ao look of a deck with a fault that its check finds", () => {
  it("says it in the check's words where no old deck is known", async () => {
    const { env } = cannedSoffice([drawing]);
    const said = notes((await runAo(["look", written("Ferry.pptx", deck(WORDS, ARROW, ASKS))], env)).text);
    expect(said).toContain(CROSSED);
    expect(said).toEqual(await checkLines(deck(WORDS, ARROW, ASKS)));
  });

  it("says what a script put there since the deck was opened, and not what the deck had", async () => {
    const { env } = cannedSoffice([drawing]);
    const file = written("Ferry.pptx", deck(WORDS, ASKS));
    expect((await runAo(["open", file], env)).exit).toBe(0);
    expect(notes((await runAo(["look", file], env)).text)).toEqual([]);
    writeFileSync(file, deck(WORDS, ASKS, ARROW));
    expect(notes((await runAo(["look", file], env)).text)).toEqual([CROSSED]);
  });

  it("goes by the copy kept when the session's request came, where no folder was open", async () => {
    const { env } = cannedSoffice([drawing]);
    const file = written("Ferry.pptx", deck(WORDS, ASKS, ARROW));
    expect(notes((await runAo(["look", file], { ...env, ...keptCopy(file, deck(WORDS, ASKS)) })).text)).toEqual([CROSSED]);
  });
});
