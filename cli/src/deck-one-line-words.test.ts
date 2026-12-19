// A piece whose words a save laid out on a line under it, written again in the one-line form `… · fits: words` with
// that line deleted, takes the words. Words refused on a piece's line hold back the deletion of the lines under it,
// and a receipt that lists a new ⚑ does not end saying no fault is new.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A new deck with one slide after its cover, of these lines, saved: slide 2. */
async function deckOf(lines: readonly string[]): Promise<string> {
  const file = written("Kelp rafts.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), `${lines.join("\n")}\n`);
  await ao("save", file);
  return file;
}

const slideLines = (file: string): string[] =>
  readFileSync(slidePath(file, 2), "utf8").split("\n");

/** Slide 2's file with the line after the one `head` matches deleted, and that one changed by `to`. */
function rewritten(file: string, head: RegExp, to: (l: string) => string): void {
  const lines = slideLines(file);
  const k = lines.findIndex((l) => head.test(l));
  writeFileSync(
    slidePath(file, 2),
    [...lines.slice(0, k), to(lines[k] ?? ""), ...lines.slice(k + 2)].join("\n"),
  );
}

const TITLE = /^\{[a-z0-9]+\} title · .* · fits$/u;

describe("a title whose words a save laid out on a line under it", () => {
  it("takes words written after its line's `: ` once no line is left under it", async () => {
    const file = await deckOf(['# slide · layout "Title Only"', "title: Hulls by slipway"]);
    const laid = slideLines(file);
    rewritten(file, TITLE, (l) => `${l}: Hulls by slipway, June`);
    const saved = await ao("save", file);
    const now = slideLines(file);
    expect({
      laid: laid.some((l) => /^ {2}\{[a-z0-9]+\} Hulls by slipway$/u.test(l)),
      head: saved.text.split("\n")[0],
      refused: saved.text.includes("Not written"),
      deleted: saved.text.includes("deleted"),
      words: now.filter((l) => l.includes("Hulls by slipway, June")).length,
      empty: now.some((l) => l.includes("⚑ empty placeholder")),
    }).toEqual({
      laid: true,
      head: "Saved Kelp rafts.pptx: 1 change written.",
      refused: false,
      deleted: false,
      words: 1,
      empty: false,
    });
  });

  it("emptied by its line's deletion, ends the receipt with no word that no fault is new", async () => {
    const file = await deckOf(['# slide · layout "Title Only"', "title: Hulls by slipway"]);
    rewritten(file, TITLE, (l) => l);
    const saved = await ao("save", file);
    const lines = saved.text.split("\n");
    expect({
      deleted: /^- slides\/02-[a-z0-9]+\.md line \d+: \{[a-z0-9]+\} deleted: "Hulls by slipway"$/mu.test(
        saved.text,
      ),
      flagged: lines.some((l) => / title: ⚑ empty placeholder\b/u.test(l)),
      noFaultNew: saved.text.includes("No fault new"),
      last: lines.at(-1)?.includes("⚑"),
    }).toEqual({ deleted: true, flagged: true, noFaultNew: false, last: true });
  });
});

describe("words written after a piece's `: ` while lines stay under it", () => {
  it("are refused, and a line deleted under it in the same save is not deleted", async () => {
    const file = await deckOf([
      '# slide · layout "Title and Content"',
      "title: Rafts at the slipway",
      "content:",
      "  Ropes are tarred",
      "  Floats are checked",
    ]);
    const before = slideLines(file);
    const content = /^\{[a-z0-9]+\} content · /u;
    const floats = /^ {2}\{[a-z0-9]+\} • Floats are checked$/u;
    // The content's line takes words after its `: `, and its second bullet's line goes.
    writeFileSync(
      slidePath(file, 2),
      before
        .flatMap((l) => (floats.test(l) ? [] : [content.test(l) ? `${l}: Net weights` : l]))
        .join("\n"),
    );
    const saved = await ao("save", file);
    const bullets = /^ {2}\{[a-z0-9]+\} • (Ropes are tarred|Floats are checked)$/u;
    expect({
      laid: [before.some((l) => content.test(l)), before.some((l) => floats.test(l))],
      head: saved.text.split("\n")[0],
      deleted: saved.text.includes("deleted:"),
      refused:
        /: not written: \{[a-z0-9]+\}'s words are on the lines under it, .*; \{[a-z0-9]+\}, deleted under it, is not deleted either$/mu.test(
          saved.text,
        ),
      back: slideLines(file).filter((l) => bullets.test(l)).length,
    }).toEqual({
      laid: [true, true],
      head: "Not saved: no line of the folder was written to Kelp rafts.pptx by this save; it keeps what the folder's earlier save wrote.",
      deleted: false,
      refused: true,
      back: 2,
    });
  });
});
