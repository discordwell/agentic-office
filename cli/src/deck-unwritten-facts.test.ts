// A fact on a piece's line that no save writes, an inset changed or a word the line's reader does not know, is refused
// by name with what to write instead, never answered as a line the file already holds, and the file keeps its own.
import { readFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck, partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const EMU = 914400;

/** Slide 1 with a text box whose four insets are 0.10 in, 6.00 × 0.50 in at x 1.00 y 6.40 in. */
const insetBoxOn = (bytes: Uint8Array): Uint8Array =>
  partsRewritten(
    bytes,
    (d) => [d.slides[0]?.part].filter((p) => p !== undefined),
    (xml) =>
      xml.replace(
        "</p:spTree>",
        `<p:sp><p:nvSpPr><p:cNvPr id="975" name="names 975"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${EMU}" y="${6.4 * EMU}"/><a:ext cx="${6 * EMU}" cy="${0.5 * EMU}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square" lIns="91440" tIns="91440" rIns="91440" bIns="91440"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1400"/><a:t>Tamsel Dunmoss, field lead</a:t></a:r></a:p></p:txBody></p:sp></p:spTree>`,
      ),
  );

const INSET = "inset l 0.10 t 0.10 r 0.10 b 0.10 in";

it("refuses an inset changed on a text box's line, saying it is shown only and what gives room", async () => {
  const file = written("survey board.pptx", insetBoxOn(generatedDeck("briefing.6")));
  expect((await ao("open", file)).exit).toBe(0);
  expect(readFileSync(slidePath(file, 1), "utf8")).toContain(INSET);
  edit(file, 1, /Tamsel Dunmoss/u, (l) => l.replace(INSET, "inset l 0.00 t 0.10 r 0.00 b 0.10 in"));
  const saved = (await ao("save", file)).text;
  expect(saved).not.toMatch(/already holds/u);
  expect(saved).toMatch(
    /"inset l 0\.00 t 0\.10 r 0\.00 b 0\.10 in" is shown only: a save does not change a box's inset.*For more room write a larger w on its line, a smaller `text N pt`, or fewer words/u,
  );
  expect((await ao("close", file, "--discard")).exit).toBe(0);
  const xml = (await ao("open", file)).exit === 0 ? readFileSync(slidePath(file, 1), "utf8") : "";
  expect(xml).toContain(INSET);
});

it("refuses a fact the line's reader does not know by its words", async () => {
  const file = written("survey board.pptx", insetBoxOn(generatedDeck("briefing.6")));
  expect((await ao("open", file)).exit).toBe(0);
  edit(file, 1, /Tamsel Dunmoss/u, (l) => l.replace(INSET, `${INSET} · letter spacing 1 pt`));
  const saved = (await ao("save", file)).text;
  expect(saved).not.toMatch(/already holds/u);
  expect(saved).toMatch(/"letter spacing 1 pt" is no fact a save writes: .*Take it off the line/u);
});
