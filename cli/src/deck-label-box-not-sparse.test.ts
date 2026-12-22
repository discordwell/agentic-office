// The flag "its words fill N% of the box" is for a box that reads as half empty. A box that holds no words is no box
// of words, and a box whose words are one line centred down it is a label (a flow's step, a tile's name): it is
// flagged only where the line is lost in its box, under a sixth of the height, and never where the box heads a lane. Words at the top of a tall box, and
// centred words on two lines under a third of it, are flagged as before.
import { readFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { openedAsMade, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck, partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const EMU = 914400;

interface Tile {
  readonly x: number;
  readonly y: number;
  readonly h: number;
  /** Its paragraphs; an empty one is an empty run. */
  readonly paras: readonly string[];
  readonly anchor: "t" | "ctr";
  /** 2.50 when absent. */
  readonly w?: number;
}

/** Slide 1 with filled rounded boxes 2.50 in wide, their words 18 pt bold and centred across. */
const tilesOn = (bytes: Uint8Array, tiles: readonly Tile[]): Uint8Array =>
  partsRewritten(
    bytes,
    (d) => [d.slides[0]?.part].filter((p) => p !== undefined),
    (xml) =>
      xml.replace(
        "</p:spTree>",
        `${tiles
          .map(
            (t, i) =>
              `<p:sp><p:nvSpPr><p:cNvPr id="${960 + i}" name="tile ${960 + i}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${t.x * EMU}" y="${t.y * EMU}"/><a:ext cx="${(t.w ?? 2.5) * EMU}" cy="${t.h * EMU}"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="1F6E8C"/></a:solidFill></p:spPr><p:txBody><a:bodyPr anchor="${t.anchor}"/><a:lstStyle/>${t.paras
                .map(
                  (w) =>
                    `<a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1800" b="1"/><a:t>${w}</a:t></a:r></a:p>`,
                )
                .join("")}</p:txBody></p:sp>`,
          )
          .join("")}</p:spTree>`,
      ),
  );

/** The words-fill flags slide 1's file shows when the deck is opened. */
async function flagged(name: string, tiles: readonly Tile[]): Promise<string[]> {
  const file = written(name, tilesOn(generatedDeck("briefing.6"), tiles));
  expect((await openedAsMade(file)).exit).toBe(0);
  return readFileSync(slidePath(file, 1), "utf8")
    .split("\n")
    .filter((l) => l.includes("⚑ its words fill"))
    .map((l) => /fill \d+% of the box(?:, and \d+ more box(?:es)?)?/u.exec(l)?.[0] ?? l);
}

const row = (h: number, anchor: Tile["anchor"], words: readonly (readonly string[])[]): Tile[] =>
  words.map((paras, i) => ({ x: 0.4 + 3.2 * i, y: 4.4, h, paras, anchor }));

it("leaves a flow's step boxes, each a one-line label centred down it, unflagged", async () => {
  const steps = [["intake"], ["sift at the weir"], ["valley trunk haul"], ["doorstep drop"]];
  expect(await flagged("crate flow.pptx", row(1.2, "ctr", steps))).toEqual([]);
});

it("leaves filled boxes that hold an empty run and no words unflagged", async () => {
  expect(await flagged("plain panels.pptx", row(1.9, "ctr", [[""], [""], [""]]))).toEqual([]);
});

it("leaves the heads of a process map's lanes unflagged, however high the lanes are", async () => {
  const lane = (y: number, head: string): Tile[] => [
    { x: 0.4, y, h: 2.4, w: 12, paras: [""], anchor: "ctr" },
    { x: 0.4, y, h: 2.4, paras: [head], anchor: "ctr" },
  ];
  expect(await flagged("lanes.pptx", [...lane(1.9, "intake"), ...lane(4.4, "doorstep drop")])).toEqual([]);
});

it("still flags a one-line label lost in a tall box, and words at the top of a box they half fill", async () => {
  const lost = await flagged("tall panels.pptx", row(2.4, "ctr", [["intake"], ["doorstep drop"]]));
  expect(lost).toHaveLength(1);
  expect(lost[0]).toMatch(/^fill 1[0-6]% of the box, and 1 more box$/u);
  const top = await flagged("top panels.pptx", row(1.2, "t", [["intake"], ["doorstep drop"]]));
  expect(top).toHaveLength(1);
  expect(top[0]).toMatch(/^fill \d+% of the box, and 1 more box$/u);
});
