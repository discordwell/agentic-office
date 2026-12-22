// A save that only moves a box leaves its words and box size as they were, so none of the faults it had before is
// called worse, though the box's words were measured again.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const EMU = 914_400;
const para = (words: string): string =>
  `<a:p><a:pPr algn="l"><a:buNone/></a:pPr><a:r><a:rPr lang="en-GB" sz="1400"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>${words}</a:t></a:r></a:p>`;
/** A text box x 9.00 y 3.20 w 3.60 h 0.90 in with no insets and no autofit, its two paragraphs taller than it. */
const tallBox = `<p:sp><p:nvSpPr><p:cNvPr id="971" name="Tally"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${9 * EMU}" y="${Math.round(3.2 * EMU)}"/><a:ext cx="${Math.round(3.6 * EMU)}" cy="${Math.round(0.9 * EMU)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="t"><a:noAutofit/></a:bodyPr><a:lstStyle/>${para("Boxes on the larch ride held 318 bats over eight nights.")}${para("Pipistrelles doubled on the last count at the upper beck.")}</p:txBody></p:sp>`;

it("calls no fault of a box worse after a save that only moves it", async () => {
  const file = written("Bat boxes.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const first = slidePath(file, 1);
  writeFileSync(
    first,
    readFileSync(first, "utf8")
      .replace(/^(\{[a-z0-9]+\} title .*): *$/mu, "$1: Bat boxes of the larch rides")
      .replace(/^ *⚑ empty placeholder.*\n/gmu, ""),
  );
  await ao("save", file);
  expect((await ao("close", file)).exit).toBe(0);
  writeFileSync(
    file,
    partsRewritten(
      readFileSync(file),
      (d) => [d.slides[0]?.part].filter((x) => x !== undefined),
      (xml) => xml.replace("</p:spTree>", `${tallBox}</p:spTree>`),
    ),
  );
  expect((await ao("open", file)).exit).toBe(0);
  const box = /^\{([a-z0-9]+)\} text box · x 9\.00 y 3\.20 /mu;
  const anchor = box.exec(readFileSync(slidePath(file, 1), "utf8"))?.[1] ?? "none";
  edit(file, 1, box, (l) => l.replace(" y 3.20 ", " y 3.30 "));
  const moved = await ao("save", file);
  expect(moved.text).toMatch(/moved to x 9\.00 y 3\.30/u);
  const now = readFileSync(slidePath(file, 1), "utf8").split("\n").find((l) => l.startsWith(`{${anchor}} `));
  expect(now).toContain("words over the layout's shape");
  expect(moved.text).toContain("No fault new since ao open is left in the file.");
});
