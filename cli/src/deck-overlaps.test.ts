// Text drawn over another piece, on generated decks: words over a band the master draws are shown on the piece's line,
// and a save that touches the slide names the overlap with the move that clears it, or the size when the slide leaves
// no room for the move, as a fault to clear whoever made it, and by how much a save made worse one the file had.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck, masterBandOn } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const OVER =
  /^- slides\/02-[a-z0-9]+\.md \{[a-z0-9]+\} text box: words over the master's shape, where the inks meet at x \d+\.\d\d y 6\.60 w \d+\.\d\d h \d+\.\d\d, up \d+\.\d\d in clears it(?:, but [^(]*)?(?: \((.+)\))?$/u;
const overs = (text: string): string[] =>
  text.split("\n").flatMap((l) => {
    const m = OVER.exec(l);
    return m === null ? [] : [m[1] ?? "unmarked"];
  });

describe("words drawn over what the master draws", () => {
  it("names a text box over the master's band in each save that touches its slide, marked when the save made it", async () => {
    const file = written("Deck.pptx", masterBandOn(generatedDeck("briefing.6")));
    await ao("open", file);
    const path = slidePath(file, 2);
    writeFileSync(
      path,
      readFileSync(path, "utf8").replace(
        /^notes \{/mu,
        "text box · x 1.00 y 6.40 w 6.00 h 0.60: Words near the foot\nnotes {",
      ),
    );
    const first = await ao("save", file);
    edit(file, 2, /: Words near the foot$/u, (l) => l.replace(": Words", ": Other words"));
    const second = await ao("save", file);
    expect({
      first: overs(first.text),
      second: overs(second.text),
      shown: /text box · .*words over the master's shape, where the inks meet at /u.test(
        await reread(file, 2),
      ),
    }).toEqual({
      first: ["new with this save"],
      second: ["unmarked"],
      shown: true,
    });
  });
});

const FAULT =
  /^- slides\/0([12])-[a-z0-9]+\.md \{[a-z0-9]+\} text box: words over the master's shape, (.*)$/u;
const faults = (text: string): string[] =>
  text.split("\n").flatMap((l) => {
    const m = FAULT.exec(l);
    return m === null ? [] : [`${m[1]}: ${(m[2] ?? "").replace(/\d+\.\d\d/gu, "N")}`];
  });

describe("words over a band, as a fault to clear", () => {
  it("names the size that clears it when the slide leaves no room for the move, and never as already so", async () => {
    const file = written("Deck.pptx", masterBandOn(generatedDeck("briefing.6")));
    await ao("open", file);
    // Slide 1's subtitle ends at y 5.00, so the box can move up; slide 2's body runs to y 6.76, over the box's top.
    pieceAdded(file, 1, "text box · x 1.00 y 6.40 w 6.00 h 0.60: Words near the foot");
    pieceAdded(file, 2, "text box · x 1.00 y 6.40 w 6.00 h 0.60: Words near the foot");
    const first = await ao("save", file);
    for (const n of [1, 2])
      edit(file, n, /: Words near the foot$/u, (l) => l.replace(": Words", ": Other words"));
    const second = await ao("save", file);
    const at = "where the inks meet at x N y N w N h N, up N in clears it";
    const sized = `${at}, but it has N in free above it, so words N in shorter clear it`;
    expect({ first: faults(first.text), second: faults(second.text) }).toEqual({
      first: [`1: ${at} (new with this save)`, `2: ${sized} (new with this save)`],
      second: [`1: ${at}`, `2: ${sized}`],
    });
    expect(second.text).toMatch(/each a fault to clear, whoever made it:$/mu);
    // With no room above, the words must shrink by the whole move.
    const two = second.text.split("\n").find((l) => FAULT.exec(l)?.[1] === "2") ?? "";
    const m =
      /up (\d+\.\d\d) in clears it, but it has 0\.00 in free above it, so words (\d+\.\d\d) /u.exec(
        two,
      );
    expect({ found: m !== null, same: m?.[1] === m?.[2] }).toEqual({ found: true, same: true });
    // The fact on the box's line is not taken for its words: the line holds one ": ", before them.
    const line = /^\{[a-z0-9]+\} text box · .*$/mu.exec(await reread(file, 2))?.[0] ?? "";
    expect(line.split(": ")).toEqual([
      expect.stringContaining("words over"),
      "Other words near the foot",
    ]);
  });

  it("says how much worse a save made a fault the file had before it", async () => {
    const file = written("Deck.pptx", masterBandOn(generatedDeck("briefing.6")));
    await ao("open", file);
    pieceAdded(file, 1, "text box · x 1.00 y 6.40 w 6.00 h 0.60: Words near the foot");
    const first = await ao("save", file);
    // The box moves 0.20 in down, so its words run 0.20 in further over the band.
    edit(file, 1, /: Words near the foot$/u, (l) => l.replace(" y 6.40 ", " y 6.60 "));
    const second = await ao("save", file);
    const fault = (text: string): string => text.split("\n").find((l) => FAULT.test(l)) ?? "";
    const was = /up (\d+\.\d\d) in clears it/u.exec(fault(first.text))?.[1];
    const mark = / \(([^()]*)\)$/u.exec(fault(second.text))?.[1];
    expect(mark).toBe(`this save made it 0.20 in worse: ${was} in cleared it before`);
  });
});
