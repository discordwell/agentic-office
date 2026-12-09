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

const PROFILED_DIR = join(import.meta.dirname, "testing/profiled");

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

/**
 * Pictures as Pillow 13.0.0 wrote them, each with an ICC profile LittleCMS 2.14 wrote (testing/profiled/make.py), and
 * the colour LittleCMS 2.19 draws each in, relative colorimetric, as make.py printed it: each profile has one table or
 * one matrix and curves, which that intent draws as they are (its perceptual intent adds black point compensation to a
 * version 4 table: 1 or 2 off here). Read without its profile, each but the sRGB one is more than 20 off in a channel.
 */
const PROFILED: Readonly<Record<string, string>> = {
  // RGB JPEG, a version 2 matrix and curves, each curve a gamma written as one entry; 3DAA5B without its profile.
  "adobe-rgb.jpg": "00AC55",
  // RGB PNG, iCCP: a version 4 matrix and parametric curves; 96643C without its profile.
  "romm-rgb.png": "CF6942",
  // CMYK JPEG, a version 4 lutAtoB: parametric and table A curves, a 16-bit grid; 2EB772 read as plain inks.
  "cmyk-v4.jpg": "89BAA6",
  // CMYK JPEG, a version 4 lutAtoB with an 8-bit grid of 5 by 4 by 6 by 3 nodes; B73D8E read as plain inks.
  "cmyk-v4-8-bit.jpg": "D989A2",
  // Grey JPEG, a grey curve as a table (50% ink prints as 70%); 808080 without its profile.
  "grey-dot-gain.jpg": "959595",
  // RGB PNG, iCCP: a version 4 lutAtoB of M curves, a matrix with offsets and B curves; B45078 without its profile.
  "rgb-lut.png": "CB527B",
  // RGB PNG, iCCP: LittleCMS's own sRGB, which draws the picture's values as they are.
  "srgb.png": "1F4E79",
};

describe("a text piece over a picture that carries an ICC profile", () => {
  it("names the colour LittleCMS draws, for RGB, grey and CMYK pictures and each kind of profile", async () => {
    const names = Object.keys(PROFILED);
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await ao("open", file);
    // Each picture 3 by 1 in on slide 3, three a row, and a text box over each in a later save.
    const x = (k: number): number => 0.5 + 4 * (k % 3);
    const y = (k: number): number => 1.5 + 1.5 * Math.floor(k / 3);
    const box = (...v: number[]): string =>
      `x ${v[0]?.toFixed(2)} y ${v[1]?.toFixed(2)} w ${v[2]?.toFixed(2)} h ${v[3]?.toFixed(2)}`;
    names.forEach((name, k) => {
      writeFileSync(join(dirname(file), name), readFileSync(join(PROFILED_DIR, name)));
      pieceAdded(file, 3, `picture · ${box(x(k), y(k), 3, 1)}: ${name}\n  alt: A colour`);
    });
    await ao("save", file);
    names.forEach((_, k) =>
      pieceAdded(file, 3, `text box · ${box(x(k) + 0.2, y(k) + 0.2, 2.6, 0.5)}: Over ${k}`),
    );
    await ao("save", file);
    // A colour within 3 of the one wanted (ao's grid interpolation is not LittleCMS's) reads as it; any other shows
    // its whole line.
    const drawn = names.map((name, k) => {
      const want = (PROFILED[name]?.match(/../gu) ?? []).map((h) => parseInt(h, 16));
      const line = lineOf(file, 3, `Over ${k}`);
      return [name, near(onOf(line), want, 3) ? PROFILED[name] : line] as const;
    });
    expect(Object.fromEntries(drawn)).toEqual(PROFILED);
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
