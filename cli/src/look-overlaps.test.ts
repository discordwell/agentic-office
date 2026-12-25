// What ao look says of words drawn over other words on a slide: that they are and how they part, never that there
// should be fewer; nothing of pieces that clicks bring in one after another, and nothing of a slide that stands as it
// was when its folder was opened. The drawing is canned: two boxes whose lines meet.
import { afterEach, expect, it } from "vitest";
import { box, type GAnim, type GPiece } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { edit } from "./testing/deck-folder.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { keptCopy } from "./testing/kept-copy.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(() => {
  removeCanned();
  removeCopies();
});

const [FIRST, SECOND, TITLE] = ["Six from the north quay", "Eight from the south quay", "Crossings"];
const line = (name: string, y: number, text: string): GPiece => ({
  ...{ kind: "shape", name, textBox: true, box: box(1, y, 5, 0.6) },
  body: { paras: [{ runs: [{ text, size: 20 }] }], anchor: "t" },
});

const deck = (animate: readonly GAnim[] = []): Uint8Array =>
  smallDeck("Ferry", [
    { layout: "Title Only", pieces: [titleOf(TITLE), line("Early", 5, FIRST), line("Late", 5.1, SECOND)], animate },
    { layout: "Title Only", pieces: [titleOf("Fares")] },
  ]);

/** The deck's two slides as a converter draws them, the lines of the first over each other. */
const drawing = (fares = "Fares"): Uint8Array => {
  const at = (x: number, down: number, text: string): string => words(x, down, text, "F 20", 540);
  return drawnPdf([[at(80, 60, TITLE), at(80, 380, FIRST), at(80, 393, SECOND)], [at(80, 60, fares)]], [960, 540]);
};

const notes = (text: string): string[] => text.split("\n").filter((l) => l.startsWith("- slide 1"));

it("says two lines are drawn over each other and how they part, not that their words be cut", async () => {
  const { env } = cannedSoffice([drawing()]);
  const said = notes((await runAo(["look", written("Ferry.pptx", deck())], env)).text);
  expect(said).toEqual([
    expect.stringMatching(/^- slide 1: the text of "Six from the north quay" \{\w+\} and of "Eight from the south quay" \{\w+\} are drawn over each other; one of them moved clear, or its box made larger, parts them$/u),
  ]);
});

it("says nothing of two that clicks bring in", async () => {
  const { env } = cannedSoffice([drawing()]);
  const file = written("Ferry.pptx", deck([{ piece: "Early", by: "piece" }, { piece: "Late", by: "piece" }]));
  expect(notes((await runAo(["look", file], env)).text)).toEqual([]);
});

it("says nothing of a slide that stands as it did when the folder was opened", async () => {
  const { env } = cannedSoffice([drawing("Fares, one way")]);
  const file = written("Ferry.pptx", deck());
  expect((await runAo(["open", file], env)).exit).toBe(0);
  edit(file, 2, /: Fares$/u, (l) => `${l}, one way`);
  const saved = await runAo(["save", file], env);
  expect(saved.exit, saved.text).toBe(0);
  const looked = await runAo(["look", file], env);
  expect(looked.text).toContain("Fares, one way");
  expect(notes(looked.text)).toEqual([]);
});

it("says nothing of a slide that stands as it did when the session's request came, where no folder was open", async () => {
  const { env } = cannedSoffice([drawing("Fares, one way")]);
  const [first, second] = [line("Early", 5, FIRST), line("Late", 5.1, SECOND)];
  const now = (fares: string): Uint8Array =>
    smallDeck("Ferry", [
      { layout: "Title Only", pieces: [titleOf(TITLE), first, second] },
      { layout: "Title Only", pieces: [titleOf(fares)] },
    ]);
  const file = written("Ferry.pptx", now("Fares, one way"));
  expect(notes((await runAo(["look", file], env)).text)).toHaveLength(1);
  expect(notes((await runAo(["look", file], { ...env, ...keptCopy(file, now("Fares")) })).text)).toEqual([]);
});
