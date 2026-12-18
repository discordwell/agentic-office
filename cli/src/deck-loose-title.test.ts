// A slide whose title is a loose text box, where its layout's title placeholder was deleted, as decks made by hand
// often have: changing the box line's word to `title` makes the layout's title placeholder with its words, with no box,
// size, font or bold of its own, so it takes the layout's place and look; deleting the box and writing `title: words`
// gives the same slide. A layout with no title, or a slide that holds one, names the line and what to write instead.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const WORDS = "Where the ferry money goes";
const BOX = /^\{[a-z0-9]+\} text box · /u;
const PLACE = /^\{[a-z0-9]+\} title · (x [\d.]+ y [\d.]+ w [\d.]+ h [\d.]+)/mu;

/** A slide's title placeholder as another tool writes a title by hand: a bold 40 pt Georgia text box. */
const looseBox = (xml: string): string =>
  xml.replace(/<p:sp>(?:(?!<\/p:sp>)[\s\S])*?type="title"[\s\S]*?<\/p:sp>/u, () =>
    [
      '<p:sp><p:nvSpPr><p:cNvPr id="40" name="TextBox 39"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>',
      '<p:spPr><a:xfrm><a:off x="548640" y="274320"/><a:ext cx="7315200" cy="914400"/></a:xfrm>',
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>',
      '<p:txBody><a:bodyPr wrap="square" rtlCol="0"/><a:lstStyle/><a:p><a:r>',
      `<a:rPr lang="en-GB" sz="4000" b="1"><a:latin typeface="Georgia"/></a:rPr><a:t>${WORDS}</a:t>`,
      "</a:r></a:p></p:txBody></p:sp>",
    ].join(""),
  );

/** A new deck whose second slide is `slide`, saved. */
async function deckWith(name: string, slide: string): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), slide);
  if ((await ao("save", file)).exit !== 0) throw new Error("the slide was not added");
  return file;
}

/** A new deck whose second slide has its title in a loose text box; and its layout's title place. */
async function looseDeck(name: string): Promise<{ file: string; place: string }> {
  const made = await deckWith(
    `${name} made.pptx`,
    `# slide · layout "Title and Content"\ntitle: ${WORDS}\ncontent:\n  • Fares\n  • Fuel\n`,
  );
  const place = PLACE.exec(readFileSync(slidePath(made, 2), "utf8"))?.[1] ?? "";
  const bytes = partsRewritten(
    new Uint8Array(readFileSync(made)),
    (d) => [d.slides[1]?.part].filter((x) => x !== undefined),
    looseBox,
  );
  const file = written(`${name}.pptx`, bytes);
  if ((await ao("open", file)).exit !== 0) throw new Error("the deck does not open");
  return { file, place };
}

/** Slide n's XML in the saved deck. */
function slideXml(file: string, n: number): string {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error("the deck does not open");
  const read = partXml(opened.doc, `/ppt/slides/slide${n}.xml`);
  return read?.ok === true ? read.xml.text : "";
}

/** The slide's title shape, and whether it carries a box, a size, a face or bold of its own. */
function titleShape(xml: string) {
  const sp =
    /<p:sp>(?:(?!<\/p:sp>)[\s\S])*?<p:ph type="title"\/>[\s\S]*?<\/p:sp>/u.exec(xml)?.[0] ?? "";
  return {
    found: sp !== "",
    words: sp.includes(`<a:t>${WORDS}</a:t>`),
    own: /<a:xfrm|\ssz="|\sb="1"|Georgia|<a:prstGeom/u.test(sp),
    box: xml.includes('txBox="1"'),
  };
}

describe("a slide whose title is a loose text box", () => {
  it("takes its layout's title when the box line's word becomes title", async () => {
    const { file, place } = await looseDeck("Ferry");
    edit(file, 2, BOX, (l) => l.replace(" text box · ", " title · "));
    const saved = await ao("save", file);
    const lines = readFileSync(slidePath(file, 2), "utf8");
    const again = await ao("save", file);
    expect({
      exit: saved.exit,
      said: /text box → title: .* is now the layout's title/u.test(saved.text),
      read: PLACE.exec(lines)?.[1],
      boxLine: BOX.test(lines.split("\n")[1] ?? ""),
      listed: readFileSync(join(`${file}.ao`, "deck.md"), "utf8").includes(`· ${WORDS}`),
      shape: titleShape(slideXml(file, 2)),
      again: /^Nothing to save/u.test(again.text),
    }).toEqual({
      exit: 0,
      said: true,
      read: place,
      boxLine: false,
      listed: true,
      shape: { found: true, words: true, own: false, box: false },
      again: true,
    });
  });

  it("takes the same title from a new title line written where the box's line was", async () => {
    const byWord = await looseDeck("By word");
    edit(byWord.file, 2, BOX, (l) => l.replace(" text box · ", " title · "));
    await ao("save", byWord.file);
    const { file } = await looseDeck("By line");
    edit(file, 2, BOX, () => `title: ${WORDS}`);
    const saved = await ao("save", file);
    expect({
      exit: saved.exit,
      refused: /not written/u.test(saved.text),
      same: slideXml(file, 2) === slideXml(byWord.file, 2),
      shape: titleShape(slideXml(file, 2)),
    }).toEqual({
      exit: 0,
      refused: false,
      same: true,
      shape: { found: true, words: true, own: false, box: false },
    });
  });

  it("is named with why where its layout has no title, and where the slide holds one", async () => {
    const file = await deckWith(
      "Blank.pptx",
      `# slide · layout "Blank"\ntext box · x 0.60 y 0.30 w 8.00 h 1.00: **${WORDS}**\n`,
    );
    edit(file, 2, BOX, (l) => l.replace(" text box · ", " title · "));
    const blank = await ao("save", file);
    const held = await looseDeck("Held");
    edit(held.file, 2, BOX, (l) => l.replace(" text box · ", " content · "));
    const twice = await ao("save", held.file);
    expect({
      blank: /layout "Blank" has no title placeholder; .*"Title and Content".* have one/u.test(
        blank.text,
      ),
      twice: /holds its content already, \{[a-z0-9]+\}/u.test(twice.text),
      nothing: /Nothing to write/u.test(blank.text + twice.text),
      exits: [blank.exit, twice.exit],
    }).toEqual({ blank: true, twice: true, nothing: false, exits: [1, 1] });
  });
});
