// Where a person's machine may break a slide's lines otherwise, or a title's typed break leaves a part that wraps,
// the save says so.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { box, type GPiece, writePptx } from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { faceBoxOn, generatedDeck } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

describe("a typeface that is not here", () => {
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
  });
});

describe("a title's typed break", () => {
  /** A new deck whose cover title is `words`, saved; the save's text. */
  async function cover(file: string, words: string): Promise<string> {
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    edit(file, 1, /^\{[a-z0-9]+\} title · /u, (l) => `${l.replace(/:.*$/u, "")}: ${words}`);
    const s = await ao("save", file);
    expect(s.exit).toBe(0);
    return s.text;
  }

  /** The ⚑ lines under the cover's title. */
  const titleFlags = (file: string): string[] => {
    const lines = readFileSync(slidePath(file, 1), "utf8").split("\n");
    const k = lines.findIndex((l) => /^\{[a-z0-9]+\} title · /u.test(l));
    const under: string[] = [];
    for (const l of lines.slice(k + 1)) {
      if (!l.startsWith("  ")) break;
      under.push(l);
    }
    return under.filter((l) => l.trim().startsWith("⚑ title"));
  };

  it("names a title whose line break leaves a part that wraps, at the save that writes it", async () => {
    const file = written("Rope works broken.pptx", new Uint8Array());
    const text = await cover(file, "From rope works↵to riverside: how the town kept its kite field");
    const flag = `⚑ title's line break leaves "to riverside: how the town kept its kite field" wrapping, so it is drawn on 3 lines`;
    expect(titleFlags(file).map((l) => l.trim().slice(0, flag.length))).toEqual([flag]);
    expect(text).toContain(flag);
    expect(text).not.toMatch(/^No fault new since ao open is left in the file\.$/mu);
  });
});

describe("a word left alone by a narrower box", () => {
  const card = (name: string, x: number, y: number, w: number, text: string): GPiece => ({
    kind: "shape",
    name,
    textBox: true,
    box: box(x, y, w, 1.2),
    body: { paras: [{ runs: [{ text, size: 18 }] }] },
  });

  /**
   * One slide of three cards 4 in wide in a row, each a sentence on one line at 18 pt, and a fourth box 2.6 in wide whose
   * sentence already wraps.
   */
  const couriers = (): Uint8Array =>
    writePptx({
      title: "Couriers",
      theme: {
        name: "Office",
        colors: {
          dk1: "000000",
          lt1: "FFFFFF",
          dk2: "44546A",
          lt2: "E7E6E6",
          accent1: "4472C4",
          accent2: "ED7D31",
          accent3: "A5A5A5",
          accent4: "FFC000",
          accent5: "5B9BD5",
          accent6: "70AD47",
          hlink: "0563C1",
          folHlink: "954F72",
        },
        major: "Calibri Light",
        minor: "Calibri",
      },
      sectionTitleSize: 40,
      slides: [
        {
          layout: "Title Only",
          pieces: [
            {
              kind: "shape",
              name: "Title 1",
              ph: { type: "title", idx: 0 },
              body: { paras: [{ runs: [{ text: "Plans" }] }] },
            },
            card("Card 1", 0.5, 2, 4, "Up to 500 parcels each week"),
            card("Card 2", 4.7, 2, 4, "Free depot collection on Fridays"),
            card("Card 3", 8.9, 2, 4, "Two vans"),
            card("Card 4", 0.5, 4.5, 2.6, "Up to 500 parcels each week"),
          ],
        },
      ],
      charts: [],
      media: [],
    });

  /** The ⚑ lines under the piece whose line holds `words` (the first such piece below line `from`). */
  function flagsUnder(text: string, words: string, from = 0): string[] {
    const lines = text.split("\n");
    const at = lines.findIndex(
      (l, i) => i >= from && /^\{[a-z0-9]+\} /u.test(l) && l.includes(words),
    );
    if (at < 0) return [];
    const end = lines.findIndex((l, i) => i > at && /^\S/u.test(l));
    return lines.slice(at + 1, end < 0 ? undefined : end).filter((l) => l.trim().startsWith("⚑"));
  }

  it("names the words a box the save narrows leaves alone on a line, and none on a box it keeps or that stays whole", async () => {
    const file = written("Couriers.pptx", couriers());
    await ao("open", file);
    const path = slidePath(file, 1);
    const opened = readFileSync(path, "utf8");
    // The three cards of the row narrowed to 2.60 in; the fourth box left as it was.
    writeFileSync(path, opened.replace(/ w 4\.00 h /gu, " w 2.60 h "));
    const saved = await ao("save", file);
    const now = readFileSync(path, "utf8");
    const fourth = now.split("\n").findIndex((l) => l.includes("x 0.50 y 4.50"));
    const first = flagsUnder(now, "Up to 500 parcels each week");
    expect({
      exit: saved.exit,
      first: first.some((l) => /leaves "(?:each )?week" alone on its last line/u.test(l)),
      second: flagsUnder(now, "Free depot collection on Fridays").some((l) =>
        / alone on its last line/u.test(l),
      ),
      third: flagsUnder(now, "Two vans").length,
      fourth: flagsUnder(now, "Up to 500 parcels each week", fourth).length,
      receipt: /New ⚑ on the slides this save changed:[\s\S]*alone on its last line/u.test(
        saved.text,
      ),
      atOpen: flagsUnder(opened, "Up to 500 parcels each week", 0).length,
    }).toEqual({
      exit: 0,
      first: true,
      second: true,
      third: 0,
      fourth: 0,
      receipt: true,
      atOpen: 0,
    });
  });
});
