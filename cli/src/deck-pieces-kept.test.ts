// A pieces block the save does not write keeps every line as written, in order, and the receipt names the line at
// fault: on a slide that exists, in place; on a new slide, in the file of the slide its add made, in that slide's form,
// so the next save reads the block once the named line is fixed.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const notWritten = (text: string, line: number): boolean =>
  new RegExp(`^- slides/\\S+ line ${line}: not written: `, "mu").test(text);

/** The lines of `text` from the first that equals `first`, as many as `count`. */
function from(text: string, first: string, count: number): string[] {
  const lines = text.split("\n");
  const at = lines.indexOf(first);
  return at < 0 ? [] : lines.slice(at, at + count);
}

async function newDeck(): Promise<string> {
  const file = written("New.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  return file;
}

describe("a pieces block on a new slide that the save does not write", () => {
  it("keeps its lines in order on the slide made, names the line, and is written once that line is fixed", async () => {
    const file = await newDeck();
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      [
        '# slide · layout "Title and Content"',
        "title: Two figures on one card",
        "content: pieces · row",
        "- stat: 6.8%",
        "  stat: target 2%",
        "  label: missing or late",
        "",
      ].join("\n"),
    );
    const first = await ao("save", file);
    const made = readFileSync(slidePath(file, 2), "utf8");
    // The block as the new slide's file was read: its items under its line.
    const block = [
      "pieces · row",
      "  - stat: 6.8%",
      "    stat: target 2%",
      "    label: missing or late",
    ];
    const kept = from(made, "pieces · row", 4);
    writeFileSync(slidePath(file, 2), made.replace("    stat: target 2%", "    text: target 2%"));
    const second = await ao("save", file);
    const cards = readFileSync(slidePath(file, 2), "utf8").split("\n");
    // A word drawn is on a piece's line, which an anchor starts; a line not written holds none.
    const drawn = (w: string): boolean =>
      cards.some((l) => /^\s*\{[a-z0-9]+\} /u.test(l) && l.includes(w));
    expect({
      named: notWritten(first.text, 5),
      kept,
      written: !/Not written/u.test(second.text),
      words: ["6.8%", "target 2%", "missing or late"].every(drawn),
    }).toEqual({ named: true, kept: block, written: true, words: true });
  });
});

describe("a pieces block on a slide that exists, with a key no piece takes", () => {
  it("keeps its lines as written and names the key's line", async () => {
    const file = await newDeck();
    const block = ["pieces · row", "  - stat: 6.8%", "    size: 3", "    label: missing or late"];
    pieceAdded(file, 1, block.join("\n"));
    const at = readFileSync(slidePath(file, 1), "utf8").split("\n").indexOf("    size: 3") + 1;
    const saved = await ao("save", file);
    const text = readFileSync(slidePath(file, 1), "utf8");
    expect({ named: notWritten(saved.text, at), kept: from(text, "pieces · row", 4) }).toEqual({
      named: true,
      kept: block,
    });
  });
});
