// One point of a chart changed alone, on generated decks: a value emptied, written as `(empty)` or left out between
// two `·`, leaves the chart and its other points, and goes from its own workbook too.
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, reread, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const SERIES = /^ {2}series "([^"]*)": (.+)$/mu;

describe("a chart's point emptied on its series line", () => {
  it("empties the points written `(empty)` or left out, in the chart and its own workbook, and keeps the rest", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.12"));
    await ao("open", file);
    const [, name = "", list = ""] = SERIES.exec(readFileSync(slidePath(file, 6), "utf8")) ?? [];
    const [a = "", b = "", c = "", ...rest] = list.split(" · ");
    const inBook = async (v: string): Promise<boolean> =>
      (await ao("find", file, v)).text
        .split("\n")
        .some((l) => l.includes("own workbook of a chart on slides/06-"));
    const had = [await inBook(b), await inBook(c)];
    edit(file, 6, SERIES, () => `  series "${name}": ${[a, "(empty)", " ", ...rest].join(" · ")}`);
    const save = await ao("save", file);
    const line = SERIES.exec(await reread(file, 6))?.[2];
    expect({
      head: save.text.split("\n")[0],
      line,
      had,
      has: [await inBook(b), await inBook(c)],
    }).toEqual({
      head: "Saved Deck.pptx: 1 change written.",
      line: [a, "(empty)", "(empty)", ...rest].join(" · "),
      had: [true, true],
      has: [false, false],
    });
  });
});
