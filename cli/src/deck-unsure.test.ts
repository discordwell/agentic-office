// A piece whose line breaks the folder cannot know, on generated decks: its line says so, and its room is counted
// with a line more, the side its anchor grows. A line more past the slide's edge or over another piece's words is
// a fault to clear, with its move; a save's receipt lists the faults it made. 18 pt words take 0.30 in a line; the
// generated slides are 7.50 in high.
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { faceBoxOn, generatedDeck } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** The first line of slide n's file that `find` takes. */
const lineOf = (file: string, n: number, find: (l: string) => boolean): string =>
  readFileSync(slidePath(file, n), "utf8").split("\n").find(find) ?? "";
const words = (l: string): boolean => l.endsWith(": Line breaks here");

describe("a piece whose line breaks are unsure here", () => {
  it("says so where a face is measured with a substitute, and names a line more past the slide's edge", async () => {
    // Words from 6.80 to 7.40 in: a line more ends them 0.20 in past the bottom edge.
    const deck = faceBoxOn(generatedDeck("briefing.6"), 2, { id: 960, face: "Verdana", y: 6.75 });
    const file = written("Deck.pptx", faceBoxOn(deck, 3, { id: 961, face: "Arial", y: 6.75 }));
    await ao("open", file);
    const unsure = lineOf(file, 2, words);
    const sure = lineOf(file, 3, words);
    expect({
      says: unsure.includes(
        " · line breaks unsure here (Verdana is measured with Liberation Sans)",
      ),
      edge: / · with a line more, its words end 0\.20 in past the bottom edge, up 0\.20 in clear/u.test(
        unsure,
      ),
      measured: sure.includes("line breaks unsure") || sure.includes("with a line more"),
    }).toEqual({ says: true, edge: true, measured: false });
  });

  it("names a line more over another piece's words, with the move that clears it", async () => {
    // Verdana's words from 5.65 to 6.25 in, a line more to 6.55; Arial's words below from 6.35 to 6.95 in.
    const deck = faceBoxOn(generatedDeck("briefing.6"), 1, { id: 962, face: "Verdana", y: 5.6 });
    const file = written("Deck.pptx", faceBoxOn(deck, 1, { id: 963, face: "Arial", y: 6.3 }));
    await ao("open", file);
    const text = readFileSync(slidePath(file, 1), "utf8").split("\n");
    const unsure = text.find((l) => words(l) && l.includes("line breaks unsure")) ?? "";
    const below = text.find((l) => words(l) && !l.includes("line breaks unsure")) ?? "";
    const anchor = /^\{([a-z0-9]+)\}/u.exec(below)?.[1] ?? "none";
    // The move: up by the overlap, 6.55 - 6.35, and the 0.03 in by which PowerPoint may draw a line lower.
    expect(unsure).toMatch(
      new RegExp(
        ` · with a line more, words over the words of \\{${anchor}\\}, where the inks meet at x 1\\.10 y 6\\.35 [^·]*, up 0\\.23 in clear`,
        "u",
      ),
    );
  });

  it("counts no line more for a short label on one line, which a substitute's widths cannot wrap", async () => {
    const file = written(
      "Deck.pptx",
      faceBoxOn(generatedDeck("briefing.6"), 2, {
        id: 966,
        face: "Verdana",
        y: 6.75,
        words: "Here",
      }),
    );
    await ao("open", file);
    expect(lineOf(file, 2, (l) => l.endsWith(": Here"))).not.toContain("line breaks unsure");
  });

  it("is sure of words in a pentagon arrow, whose text area its definition gives", async () => {
    const file = written(
      "Deck.pptx",
      faceBoxOn(generatedDeck("briefing.6"), 1, {
        id: 964,
        face: "Arial",
        y: 0.3,
        prst: "homePlate",
      }),
    );
    await ao("open", file);
    expect(lineOf(file, 1, words)).toMatch(/^\{\w+\} pentagon arrow · /u);
    expect(lineOf(file, 1, words)).not.toContain("line breaks unsure here");
  });

  it("measures a face that is not installed with one made to its widths, and calls its breaks sure", async () => {
    const file = written(
      "Deck.pptx",
      faceBoxOn(generatedDeck("briefing.6"), 2, { id: 968, face: "Segoe UI Semilight", y: 6.75 }),
    );
    await ao("open", file);
    const line = lineOf(file, 2, words);
    expect({
      face: line.includes(
        "font Segoe UI Semilight (drawn here with Selawik Semilight, same widths)",
      ),
      unsure: line.includes("line breaks unsure"),
    }).toEqual({ face: true, unsure: false });
  });

  it("counts no line more where its substitute is measured wider than its face", async () => {
    // Segoe UI Semilight italic is measured with Liberation Sans Italic, which PowerPoint's own widths show wider.
    const file = written(
      "Deck.pptx",
      faceBoxOn(generatedDeck("briefing.6"), 2, {
        id: 967,
        face: "Segoe UI Semilight",
        italic: true,
        y: 6.75,
      }),
    );
    await ao("open", file);
    const line = lineOf(file, 2, (l) => l.endsWith(": *Line breaks here*"));
    expect({
      says: line.includes(
        " · line breaks unsure here (measured with a wider face, so no more lines than shown)",
      ),
      more: line.includes("with a line more"),
    }).toEqual({ says: true, more: false });
  });

  it("lists in a save's last lines the faults a line more makes", async () => {
    const file = written(
      "Deck.pptx",
      faceBoxOn(generatedDeck("briefing.6"), 2, { id: 965, face: "Verdana", y: 5.0 }),
    );
    await ao("open", file);
    edit(file, 2, /: Line breaks here$/u, (l) => l.replace(/ y [\d.]+ /u, " y 6.75 "));
    const save = await ao("save", file);
    const lines = save.text.split("\n");
    const at = lines.findIndex((l) => l.startsWith("Faults new since ao open"));
    expect({
      section: at >= 0,
      fault:
        lines
        .slice(at)
        .filter((l) =>
          /^- slides\/02-[a-z0-9]+\.md line \d+ \{[a-z0-9]+\} text box: with a line more, its words end 0\.20 in past the bottom edge, up 0\.20 in clear/u.test(l),
        ).length === 1,
    }).toEqual({ section: true, fault: true });
  });
});
