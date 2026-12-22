// A copied slide's file with a line added where the slide holds joined boxes and words that run past their box: the
// arrow's line names its two ends by their anchors, which the copy has others of, and the save tells of the copy's words
// what it does not tell of the first slide's. The copy's pieces are the first slide's all the same, one for one, and the
// line is written.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

const EMU = 914_400;
/** A text box 0.6 in high whose words take two lines at 20 pt, and one at a size the save names. */
const LONG = `<p:sp><p:nvSpPr><p:cNvPr id="91" name="Note 91"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${EMU}" y="${4 * EMU}"/><a:ext cx="${2 * EMU}" cy="${Math.round(0.6 * EMU)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="2000"/><a:t>Lift the trays in May</a:t></a:r></a:p></p:txBody></p:sp>`;

it("writes the line a copy adds on a slide of joined boxes", async () => {
  const made = written("new Trays.pptx", new Uint8Array());
  rmSync(made);
  await ao("new", made);
  writeFileSync(
    join(`${made}.ao`, "slides", "01a.md"),
    ['# slide · layout "Title Only"', "title: Trays", "pieces · row · x 0.60 y 1.85 w 12.00 h 1.40", "  - heading: Sow", "  - heading: Lift", ""].join("\n"),
  );
  expect((await ao("save", made)).exit).toBe(0);
  pieceAdded(made, 2, 'arrow from "Sow" to "Lift"');
  expect((await ao("save", made, "--close")).exit).toBe(0);
  const bytes = partsRewritten(
    new Uint8Array(readFileSync(made)),
    (d) => (d.slides[1] === undefined ? [] : [d.slides[1].part]),
    (xml) => xml.replace("</p:spTree>", `${LONG}</p:spTree>`),
  );
  const file = written("Trays.pptx", bytes);
  await ao("open", file);
  const own = readFileSync(slidePath(file, 2), "utf8");
  expect(own).toMatch(/^ *\{\w+\} arrow from \{\w+\} \w+ to \{\w+\} \w+ · /mu);
  writeFileSync(join(`${file}.ao`, "slides", "02b.md"), `${own.trimEnd()}\ntext box · x 6.00 y 5.00 w 5.00 h 0.50: Label each tray\n`);
  const s = await ao("save", file);
  expect(s.text).not.toMatch(/did not copy one for one/u);
  expect(s.exit, s.text).toBe(0);
  const words = [...deckPart(file, "/ppt/slides/slide3.xml").matchAll(/<a:t>([^<]*)</gu)].map((m) => m[1]);
  expect(words).toEqual(expect.arrayContaining(["Trays", "Sow", "Lift", "Lift the trays in May", "Label each tray"]));
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
});
