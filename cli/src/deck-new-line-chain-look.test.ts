// A line added to a free box looks as the line beside it where that line states nothing for itself: on a card whose
// words are white by the card's own style it is white, in a label whose own list style centres small words it is centred
// and small. The deck's text elsewhere, large, dark and left, is no look of theirs. A line typed one level deeper has that
// look too, and so has a line moved in from another box.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const EMU = 914_400;
const at = (x: number, y: number, w: number, h: number): string =>
  `<a:xfrm><a:off x="${x * EMU}" y="${y * EMU}"/><a:ext cx="${w * EMU}" cy="${h * EMU}"/></a:xfrm>`;
const said = (words: string, look = ""): string => `<a:p><a:r><a:rPr lang="en-US"${look}/><a:t>${words}</a:t></a:r></a:p>`;
const ref = (name: string, idx: string, colour: string): string => `<a:${name} idx="${idx}"><a:schemeClr val="${colour}"/></a:${name}>`;

/** As another tool draws them: a card whose style alone makes its words white, and a label whose list style sets its words. */
const CARD = `<p:sp><p:nvSpPr><p:cNvPr id="91" name="Card 1"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${at(5, 2, 4, 2.5)}<a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="2E6B4F"/></a:solidFill></p:spPr><p:style>${ref("lnRef", "0", "accent1")}${ref("fillRef", "1", "accent1")}${ref("effectRef", "0", "accent1")}${ref("fontRef", "minor", "lt1")}</p:style><p:txBody><a:bodyPr wrap="square" anchor="ctr"/><a:lstStyle/>${said("Towpath", ' sz="1600"')}${said("shingle relaid by summer", ' sz="1600"')}</p:txBody></p:sp>`;
const LABEL = `<p:sp><p:nvSpPr><p:cNvPr id="92" name="Label 1"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>${at(0.5, 3.5, 4, 1.5)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square"/><a:lstStyle><a:lvl1pPr algn="ctr"><a:defRPr sz="1100"/></a:lvl1pPr></a:lstStyle>${said("Bollards painted")}${said("in 2029")}</p:txBody></p:sp>`;

let file = "";

beforeEach(async () => {
  const made = written("Lock works.pptx", new Uint8Array());
  rmSync(made);
  expect((await ao("new", made)).exit).toBe(0);
  const slide = (f: string, ls: string[]): void =>
    writeFileSync(join(`${made}.ao`, "slides", f), `${['# slide · layout "Title Only"', ...ls].join("\n")}\n`);
  slide("01a.md", ["title: Lock works"]);
  // Text boxes on three slides, so that the deck has a habit for its text: 18 pt, left and dark.
  for (const n of ["1", "2", "3"]) slide(`01b${n}.md`, [`title: Reach ${n}`, `text box · x 1.00 y 2.00 w 6.00 h 1.00: dredging of reach ${n}`]);
  expect((await ao("save", made, "--close")).exit).toBe(0);
  const bytes = partsRewritten(
    new Uint8Array(readFileSync(made)),
    (d) => (d.slides[1] === undefined ? [] : [d.slides[1].part]),
    (xml) => xml.replace("</p:spTree>", `${CARD}${LABEL}</p:spTree>`),
  );
  file = written("Lock works again.pptx", bytes);
  expect((await ao("open", file)).exit).toBe(0);
});

/** The facts of the piece on slide 2 that `find` heads, but for how its words fit. */
const factsOf = (find: RegExp): string =>
  (readFileSync(slidePath(file, 2), "utf8").split("\n").find((l) => find.test(l)) ?? "").replace(/ · (?:fits|needs)[^·]*/gu, "").trimEnd();

/** The slide's file with `lines` put after the line of `words`, saved. */
async function saved(words: string, line: string): Promise<void> {
  const path = slidePath(file, 2);
  const ls = readFileSync(path, "utf8").split("\n");
  ls.splice(ls.findIndex((l) => l.endsWith(` ${words}`)) + 1, 0, line);
  writeFileSync(path, ls.join("\n"));
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  expect(readFileSync(path, "utf8")).toContain(line.trim().replace(/^\{\w+\} /u, ""));
}

const CARD_LINE = / rounded rectangle · /u;
const LABEL_LINE = / text box · x 0\.50 /u;

describe("a line added to a box whose lines leave their look to the box", () => {
  it.each([
    ["a card white by its style", CARD_LINE, "Towpath", "  posts set at the lock"],
    ["a label small and centred by its list style", LABEL_LINE, "in 2029", "  checked twice"],
    ["a card, one level deeper", CARD_LINE, "Towpath", "    posts set at the lock"],
  ])("looks as they do: %s", async (_, find, after, line) => {
    const was = factsOf(find);
    expect(was).toMatch(/ · x /u);
    await saved(after, line);
    expect(factsOf(find)).toBe(was);
  });

  it("looks as they do where it is moved in from another box", async () => {
    const was = factsOf(CARD_LINE);
    const path = slidePath(file, 2);
    const text = readFileSync(path, "utf8");
    const line = text.split("\n").find((l) => l.endsWith(" in 2029")) ?? "";
    writeFileSync(path, text.replace(`${line}\n`, ""));
    await saved("Towpath", line);
    expect(factsOf(CARD_LINE)).toBe(was);
  });
});
