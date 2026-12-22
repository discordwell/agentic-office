// A ⚑ line offers to put a piece back only where the look it puts back is the one the piece had before the save that
// made the departure: a tile whose words were white at open, set to a theme colour by a save, is offered no put back
// to its class's dark words (words on their own fill are judged against it, so no ⚑ names that colour at all), and
// deleting ⚑ lines leaves the words as the save set them.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, writePptx, type GColor, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const BACK = "(delete this line to put it back)";

const THEME = {
  name: "Office",
  colors: {
    dk1: "000000",
    lt1: "FFFFFF",
    dk2: "44546A",
    lt2: "E7E6E6",
    accent1: "1F5C8A",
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
} as const;

const title = (text: string): GPiece => ({
  kind: "shape",
  name: "Title 1",
  ph: { type: "title", idx: 0 },
  body: { paras: [{ runs: [{ text }] }] },
});

const caption = (text: string): GSlide => ({
  layout: "Title Only",
  pieces: [
    title(`Sheet of the quartz tally, ${text}`),
    {
      kind: "shape",
      name: "TextBox 2",
      textBox: true,
      box: box(0.9, 2.6, 11.5, 1.0),
      body: { paras: [{ runs: [{ text: `Barrow count at ${text}`, size: 28 }] }] },
    },
  ],
});

/** Three slides of dark captions, then a dark tile whose words are white by hex. */
const tiles = (): Uint8Array =>
  writePptx({
    title: "Tilework",
    theme: THEME,
    sectionTitleSize: 40,
    slides: [
      caption("the north pit"),
      caption("the east pit"),
      caption("the south pit"),
      {
        layout: "Title Only",
        pieces: [
          title("Quartz per barrow"),
          {
            kind: "shape",
            name: "Rounded Rectangle 2",
            geom: "roundRect",
            box: box(7.4, 2.4, 4.4, 2.6),
            fill: { slot: "accent1" },
            body: { paras: [{ runs: [{ text: "4.7 crates", size: 28, color: { rgb: "FFFFFF" } }] }] },
          },
        ],
      },
    ],
    charts: [],
    media: [],
  });

it("offers no put back to the class's colour of words that were white before the save set them", async () => {
  const file = written("Tilework.pptx", tiles());
  expect((await ao("open", file)).exit).toBe(0);
  const path = slidePath(file, 4);
  const opened = readFileSync(path, "utf8");
  expect(opened).toMatch(/ words FFFFFF on accent1: 4\.7 crates$/mu);
  writeFileSync(path, opened.replace(/ words FFFFFF on accent1: 4\.7/u, " words lt1 on accent1: 4.7"));
  expect((await ao("save", file)).exit).toBeLessThanOrEqual(1);
  const set = readFileSync(path, "utf8");
  const flags = set.split("\n").filter((l) => l.trim().startsWith("⚑ colour"));
  expect({ flags: flags.length > 0, offers: flags.filter((l) => l.endsWith(BACK)) }).toEqual({
    flags: false,
    offers: [],
  });
  writeFileSync(path, set.split("\n").filter((l) => !l.trim().startsWith("⚑ colour")).join("\n"));
  const s = await ao("save", file);
  expect(s.text).not.toContain("put back");
  expect(readFileSync(path, "utf8")).toMatch(/ words lt1 on accent1[^:]*: 4\.7 crates$/mu);
});

/** A slide whose content placeholder holds one line in `color`, or in its own colour. */
const line = (text: string, color?: GColor): GSlide => ({
  layout: "Title and Content",
  pieces: [
    title(`Sheet of the quartz tally, ${text}`),
    {
      kind: "shape",
      name: "Content 2",
      ph: { type: "obj", idx: 1 },
      body: { paras: [{ runs: [{ text: `Barrow count at ${text}`, ...(color === undefined ? {} : { color }) }] }] },
    },
  ],
});

/** Three slides of dark lines, then one whose line is red by hex: it departs from its class before any save. */
const redLine = (): Uint8Array =>
  writePptx({
    title: "Tally",
    theme: THEME,
    sectionTitleSize: 40,
    slides: [
      line("the north pit"),
      line("the east pit"),
      line("the south pit"),
      line("the west pit", { rgb: "B03A2E" }),
    ],
    charts: [],
    media: [],
  });

it("offers no put back on a piece a save changed that departed from its class before the save", async () => {
  const file = written("Tally.pptx", redLine());
  expect((await ao("open", file)).exit).toBe(0);
  const path = slidePath(file, 4);
  const opened = readFileSync(path, "utf8");
  expect(readFileSync(join(`${file}.ao`, "deck.md"), "utf8")).toMatch(/^- in colour B03A2E, none of the theme's: once, on slide 4$/mu);
  writeFileSync(path, opened.replace(" words B03A2E on FFFFFF", " words accent2 on FFFFFF"));
  expect((await ao("save", file)).exit).toBeLessThanOrEqual(1);
  const flags = readFileSync(path, "utf8")
    .split("\n")
    .filter((l) => l.includes(" colour ") && l.trim().startsWith("⚑"));
  expect(flags.map((l) => l.trim())).toEqual(["⚑ in colour accent2 where the deck's body text is in colour tx1"]);
});
