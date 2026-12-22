// A save's receipt says ao undo puts the file back, and most work ends with a close, so an undo after the close puts
// it back too, for a day, whatever the file is, with the folder or without one. Where the file changed since, or
// nothing is kept, it says so at once, and never asks for an open that has nothing to undo either.
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it, vi } from "vitest";
import { bookFile } from "./testing/books.ts";
import { ao, edit } from "./testing/deck-folder.ts";
import { footerDeck } from "./testing/decks.ts";
import { bodyLines, editBody, removeCopies, written } from "./testing/files.ts";
import { textPdf } from "./testing/page-files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(() => {
  vi.useRealTimers();
  removeCopies();
});

const para = (t: string): string => `<w:p><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
const note = (): string =>
  wordFile("Oars.docx", para("Six oars hang in the shed.") + para("Two are cracked."));

/** One edit of the file's folder, saved. */
async function saved(file: string, from: string, to: string, ...flags: string[]): Promise<string> {
  await ao("open", file);
  editBody(file, (lines) => lines.map((l) => l.replace(from, to)));
  const said = await ao("save", file, ...flags);
  expect(said.exit, said.text).toBe(0);
  return said.text;
}

const isBack = (file: string, was: Uint8Array): boolean => readFileSync(file).equals(was);

describe("an undo after the close", () => {
  it("puts each save back, one a call, and leaves no folder", async () => {
    const file = note();
    const first = readFileSync(file);
    await saved(file, "Six", "Seven");
    const second = readFileSync(file);
    const said = await saved(file, "Two", "Three", "--close");
    expect(said).toContain('ao undo "Oars.docx" puts the file back');
    const one = await ao("undo", file);
    expect({ exit: one.exit, back: isBack(file, second) }, one.text).toEqual({ exit: 0, back: true });
    expect(one.text).toContain("Undone: Oars.docx is back as it was before its last save.");
    const two = await ao("undo", file);
    expect({ exit: two.exit, back: isBack(file, first) }, two.text).toEqual({ exit: 0, back: true });
    expect((await ao("undo", file)).text).toContain("Nothing to undo");
    expect(existsSync(`${file}.ao`)).toBe(false);
  });

  it("works in a folder laid out again, with the words it had, and tracks nothing", async () => {
    const file = note();
    const first = readFileSync(file);
    await saved(file, "Six", "Seven", "--close", "--track");
    await ao("open", file, "--track");
    const undo = await ao("undo", file);
    expect({ exit: undo.exit, back: isBack(file, first) }, undo.text).toEqual({ exit: 0, back: true });
    expect(bodyLines(file).join("\n")).toContain("Six oars hang in the shed.");
  });

  it("goes on past the last close to the saves before it", async () => {
    const file = note();
    const first = readFileSync(file);
    await saved(file, "Six", "Seven", "--close");
    await saved(file, "Two", "Three", "--close");
    await ao("undo", file);
    await ao("undo", file);
    expect(isBack(file, first)).toBe(true);
  });

  it("leaves a file another program changed since", async () => {
    const file = note();
    await saved(file, "Six", "Seven", "--close");
    const theirs = readFileSync(wordFile("Oars.docx", para("No oars are left.")));
    writeFileSync(file, theirs);
    const undo = await ao("undo", file);
    expect({ exit: undo.exit, left: isBack(file, theirs) }).toEqual({ exit: 1, left: true });
    expect(undo.text).toContain("Not undone: Oars.docx changed on disk since");
  });

  it("says at once that nothing is kept, of a file no save wrote and a day after the close", async () => {
    const file = note();
    await ao("open", file);
    await ao("close", file);
    const none = await ao("undo", file);
    expect(none.text).toContain("Nothing to undo: no save of Oars.docx is kept.");
    expect(none.text).not.toContain("ao open");
    await saved(file, "Six", "Seven", "--close");
    const now = readFileSync(file);
    vi.useFakeTimers({ toFake: ["Date"], now: Date.now() + 25 * 60 * 60_000 });
    expect((await ao("undo", file)).text).toContain("Nothing to undo: no save of Oars.docx is kept.");
    expect(isBack(file, now)).toBe(true);
  });

  it("is not promised by a close that could keep nothing", async () => {
    const file = note();
    await saved(file, "Six", "Seven");
    for (const key of ["AO_DATA", "CLAUDE_PLUGIN_DATA", "XDG_CACHE_HOME", "HOME", "TMPDIR"])
      vi.stubEnv(key, "/dev/null/none");
    const close = await ao("close", file);
    expect(close.exit).toBe(0);
    expect(close.text).toContain("ao undo cannot take back a save of Oars.docx from now on");
    expect((await ao("undo", file)).text).toContain("Nothing to undo");
  });
});

/** A file of each other kind, and one edit of its folder. */
const OTHERS: readonly (readonly [string, () => string, (file: string) => void])[] = [
  [
    "a workbook",
    () => {
      const s = new XSheet("Oars");
      s.line(1, 1, [{ v: "Oars" }, { v: 6 }]);
      return bookFile("Oars.xlsx", [s]);
    },
    (file) => {
      const sheet = join(`${file}.ao`, "sheets/Oars.md");
      writeFileSync(sheet, readFileSync(sheet, "utf8").replace(/\b6\b/u, "7"));
    },
  ],
  [
    "a deck",
    () => written("Oars.pptx", footerDeck()),
    (file) => edit(file, 1, /Findings/u, (l) => l.replace("Findings", "Counts")),
  ],
  [
    "a PDF",
    () => written("Oars.pdf", textPdf([{ lines: ["Oars one"] }, { lines: ["Oars two"] }])),
    (file) => {
      const order = join(`${file}.ao`, "page-order.md");
      const lines = readFileSync(order, "utf8").split("\n");
      writeFileSync(order, lines.filter((l) => !l.includes("page 2 ·")).join("\n"));
    },
  ],
];

it.each(OTHERS)("an undo after the close puts %s back, in a folder laid out again too", async (_, made, change) => {
  const file = made();
  const was = readFileSync(file);
  for (const again of [false, true]) {
    await ao("open", file);
    change(file);
    const save = await ao("save", file, "--close");
    expect(save.exit, save.text).toBe(0);
    expect(isBack(file, was)).toBe(false);
    if (again) await ao("open", file);
    const undo = await ao("undo", file);
    expect({ exit: undo.exit, back: isBack(file, was) }, undo.text).toEqual({ exit: 0, back: true });
    await ao("close", file);
  }
});
