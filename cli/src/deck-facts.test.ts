// What a line can set, and what the deck holds of it, stated in the folder: the languages the words are marked in and
// where, a table's style beside its header-row mark, the colours of words and of what is drawn behind them, and a
// table refit to its rows that a viewer draws the same, so an accessibility check need not read the package's XML or
// sample drawings for them. Generated decks.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import {
  generatedDeck,
  langOn,
  masterBandOn,
  plainTableOn,
  tallTableOn,
  unmarkedTableOn,
} from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { flatCmykProfile, solidJpeg, yccOf } from "./testing/jpeg.ts";
import { bandPng } from "./testing/png.ts";
import { TASKS } from "./testing/tasks.ts";

afterEach(removeCopies);

const deckMd = (file: string): string => readFileSync(join(`${file}.ao`, "deck.md"), "utf8");
const lineOf = (file: string, n: number, words: string): string =>
  readFileSync(slidePath(file, n), "utf8")
    .split("\n")
    .find((l) => l.endsWith(words)) ?? `no line ends "${words}"`;

describe("deck.md", () => {
  it("names each language the words are marked in, with the slides that hold it", async () => {
    const file = written("Deck.pptx", langOn(generatedDeck("briefing.6"), 3, "fr-FR"));
    await ao("open", file);
    const line =
      deckMd(file)
        .split("\n")
        .find((l) => l.startsWith("The text's languages")) ?? "";
    expect({
      french: line.includes("fr-FR on slide 3"),
      english: /\ben-US on slides /u.test(line),
    }).toEqual({ french: true, english: true });
  });
});

describe("a table's line", () => {
  it("names the table's style right after its header-row mark", async () => {
    const file = written("Deck.pptx", unmarkedTableOn(generatedDeck("briefing.6"), 4));
    await ao("open", file);
    // The generator's one table style (its tableStyles.xml).
    const style = ' · no header row marked · table style "Medium Style 2 - Accent 1"';
    expect(readFileSync(slidePath(file, 4), "utf8")).toContain(style);
  });
});

describe("a text piece's colours", () => {
  it("names words over a filled shape of the master with that shape's colour, and the usual colours in deck.md", async () => {
    const file = written("Deck.pptx", masterBandOn(generatedDeck("briefing.6")));
    await ao("open", file);
    pieceAdded(file, 3, "text box · x 1.00 y 6.70 w 4.00 h 0.50: Over the band");
    await ao("save", file);
    expect({
      // masterBandOn's band is 1F4E79.
      band: / · words [0-9A-F]{6} on 1F4E79\b/u.test(lineOf(file, 3, "Over the band")),
      usual: /^A text piece's words are [0-9A-F]{6} on /mu.test(deckMd(file)),
    }).toEqual({ band: true, usual: true });
  });

  it("names words over a picture with the picture's colour there, said to be a sample", async () => {
    const line = await overPicture("band.png", bandPng(40, 10, 0, 0));
    // bandPng's ink is 1F4E79, the whole image when its band starts at row 0.
    expect(line).toContain("on 1F4E79 (a sample of a picture on the slide)");
  });
});

/** The line of a text box saved over a picture saved before it, from `name` beside the deck. */
async function overPicture(name: string, bytes: Uint8Array): Promise<string> {
  const file = written("Deck.pptx", generatedDeck("briefing.6"));
  await ao("open", file);
  writeFileSync(join(dirname(file), name), bytes);
  pieceAdded(file, 3, `picture · x 1.00 y 3.00 w 4.00 h 1.00: ${name}\n  alt: A band`);
  await ao("save", file);
  // A save adds new text boxes before new pictures, so the words go in a save after the picture's.
  pieceAdded(file, 3, "text box · x 1.20 y 3.20 w 3.00 h 0.50: Over the band");
  await ao("save", file);
  return lineOf(file, 3, "Over the band");
}

/** The colour a line says its words are drawn on, as red, green and blue. */
const onOf = (line: string): number[] =>
  (/ on ([0-9A-F]{6}) /u.exec(line)?.[1]?.match(/../gu) ?? []).map((h) => parseInt(h, 16));

describe("a text piece over a JPEG", () => {
  it("names the JPEG's colour there, said to be a sample", async () => {
    // Y 0x55 with no colour: grey 555555 in every pixel.
    const line = await overPicture("grey.jpg", solidJpeg(32, 16, [0x55, 128, 128]));
    expect(line).toContain("on 555555 (a sample of a picture on the slide)");
  });

  it("reads Adobe's YCCK with its inks inverted, as a viewer draws it", async () => {
    // 00FF73 with no black: its inverted inks are 00FF73 itself, held as the YCbCr of FF008C, and K 255.
    const line = await overPicture(
      "green.jpg",
      solidJpeg(32, 16, [...yccOf(0xff, 0x00, 0x8c), 255], 2),
    );
    expect({
      near:
        onOf(line).length === 3 &&
        onOf(line).every((v, i) => Math.abs(v - ([0x00, 0xff, 0x73][i] ?? -9)) <= 3),
      sample: line.includes("(a sample of a picture on the slide)"),
    }).toEqual({ near: true, sample: true });
  });

  it("reads a CMYK JPEG through the ICC profile it carries", async () => {
    // No ink is white read without the profile; the profile draws every ink at L* 53.59, sRGB's 808080.
    const line = await overPicture(
      "grey.jpg",
      solidJpeg(32, 16, [255, 255, 255, 255], 0, flatCmykProfile([53.59, 0, 0])),
    );
    expect({ near: near(onOf(line), [0x80, 0x80, 0x80], 2) }).toEqual({ near: true });
  });

  it("names the colour PowerPoint draws behind a cover's subtitle, from a CMYK picture with its profile", async () => {
    // The layout's background is a CMYK JPEG Photoshop wrote with U.S. Web Coated (SWOP) v2 in nine APP2 chunks:
    // 100% cyan and 55% yellow there. Drawn through that profile it is teal (macOS ColorSync 00A895, LittleCMS
    // 00A995); its inks read as plain RGB give 00FF73.
    const file = written(
      "Deck.pptx",
      readFileSync(join(TASKS, "q2-deck-accessible-publish/public.pptx")),
    );
    await ao("open", file);
    const line =
      readFileSync(slidePath(file, 1), "utf8")
        .split("\n")
        .find((l) => / subtitle · .* · words /u.test(l)) ?? "";
    expect({
      near: near(onOf(line), [0x00, 0xa8, 0x95], 6),
      sample: line.includes("(a sample of the layout's background picture)"),
    }).toEqual({ near: true, sample: true });
  });
});

const near = (got: readonly number[], want: readonly number[], by: number): boolean =>
  got.length === 3 && got.every((v, i) => Math.abs(v - (want[i] ?? -999)) <= by);

describe("a table frame a save refits to its rows", () => {
  it("is named as drawn the same, with nothing to do", async () => {
    const file = written("Deck.pptx", tallTableOn(plainTableOn(generatedDeck("briefing.6"), 4), 4));
    await ao("open", file);
    // Marking the header row is a table write, which sets the frame to its rows' height.
    edit(file, 4, /^\{[a-z0-9]+\} content · table /u, (l) =>
      l.replace(" · no header row marked", ""),
    );
    const saved = await ao("save", file);
    const lines = saved.text.split("\n");
    const at = lines.indexOf("Refit by the save, though no line moved or sized them:");
    expect({
      exit: saved.exit,
      refit: at >= 0,
      same: (lines[at + 1] ?? "").endsWith("nothing is to be done)"),
    }).toEqual({ exit: 0, refit: true, same: true });
  });
});
