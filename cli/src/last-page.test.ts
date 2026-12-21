// A save's line for a last page that holds only a few lines, from a layout that a stand-in soffice draws: in a new
// document, at each save, with the folder lines the page opens and closes with, its footer not counted; not where the
// last page holds more than a quarter of the page before's lines, nor in a document that held words when it was opened.
import { rmSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, written } from "./testing/files.ts";
import { drawing, para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/**
 * A note's lines, each in words of its own: lines that differ only in their numbers read as a header or footer
 * repeated on each page, as a page number does.
 */
const WORDS = [
  "The boat shed opens at eight on weekdays from the first of May.",
  "Members collect a key from the front desk before each session.",
  "Rowing crews book the slipway a week ahead through the club office.",
  "Juniors under twelve need a grown member with them on the water.",
  "Life jackets hang on the pegs by the door and go back there after use.",
  "Oars are stored by length, longest at the back of the rack.",
  "A broken rigger goes in the repair log with the boat's name.",
  "The pontoon is shut when the river runs above the red mark.",
  "Lockers are cleared each autumn, so take your kit home by October.",
  "Guests pay a small fee at the desk and sign the visitors' sheet.",
  "Coaching sessions run on Tuesday and Thursday evenings in summer.",
  "Please hose down each hull before it is lifted onto its trestles.",
  "Bicycles stay in the yard and never lean against the shed doors.",
  "Lost property waits in the blue crate beside the kitchen hatch.",
  "Questions about these hours go to the secretary by letter or email.",
  "Thank you for keeping the shed tidy for everyone who rows here.",
];
const NAMED = "the last, holds only";

/** Pages that draw WORDS, the first `first` on page 1 and the rest on page 2, each over its footer. */
const pages = (first: number): string[][] => [
  [...WORDS.slice(0, first), "Page 1 of 2"],
  [...WORDS.slice(first), "Page 2 of 2"],
];

/** A new Word file given WORDS and saved, the save's layout drawn as `env` draws it. */
async function newNote(env: Record<string, string>): Promise<{ file: string; text: string }> {
  const file = written("Note.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (lines) =>
    lines.flatMap((l) =>
      /^\{[0-9a-z]{6}\}$/u.test(l) ? [`${l} ${WORDS[0] ?? ""}`, ...WORDS.slice(1)] : [l],
    ),
  );
  const saved = await runAo(["save", file], env);
  expect(saved.exit).toBe(0);
  return { file, text: saved.text };
}

const anchorOf = (file: string, words: string): string =>
  /^\{([0-9a-z]{6})\}/u.exec(bodyLines(file).find((l) => l.includes(words)) ?? "")?.[1] ?? "";

describe("a last page that holds only a few lines", () => {
  it("is named after a save that wrote a new document onto it, by its lines and its first and last line", async () => {
    const { file, text } = await newNote(drawing(pages(13)));
    const [first = "", last = ""] = [WORDS[13], WORDS[15]];
    expect(text).toContain(
      `page 2, the last, holds only 3 lines ({${anchorOf(file, first)}} to {${anchorOf(file, last)}})`,
    );
  });

  it("asks only for words that are the writer's to shorten, and says to leave the page where they are not", async () => {
    const { text } = await newNote(drawing(pages(13)));
    const line = text.split("\n").find((l) => l.includes(NAMED)) ?? "";
    expect(line).toContain("where the words are yours to shorten, fit them on page 1 by condensing");
    expect(line).toMatch(/is not cut for a page: then leave the page, and say so\.$/u);
    expect(line).not.toContain("by cutting");
  });

  it("is named again at a later save of the new document while the page stays so", async () => {
    const { file } = await newNote(drawing(pages(13)));
    editBody(file, (lines) =>
      lines.map((l) => l.replace("at eight on weekdays", "at nine on weekdays")),
    );
    const saved = await runAo(["save", file], drawing(pages(13)));
    expect({ exit: saved.exit, named: saved.text.includes(NAMED) }).toEqual({
      exit: 0,
      named: true,
    });
  });

  it("is not named where it holds more than a quarter of the lines of the page before it", async () => {
    expect((await newNote(drawing(pages(10)))).text).not.toContain(NAMED);
  });

  it("is not named in a document that held words when it was opened", async () => {
    const file = wordFile("Note.docx", WORDS.map((w) => para(w)).join(""));
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, (lines) =>
      lines.map((l) => l.replace("at eight on weekdays", "at nine on weekdays")),
    );
    const saved = await runAo(["save", file], drawing(pages(13)));
    expect({ exit: saved.exit, named: saved.text.includes(NAMED) }).toEqual({
      exit: 0,
      named: false,
    });
  });
});
