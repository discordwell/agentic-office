// A deck `ao new` makes whose second slide gets shapes written as XML, for looks a file holds that no line of a folder
// writes, and what the folder then says of it.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { ao, slidePath } from "./deck-folder.ts";
import { partsRewritten } from "./decks.ts";
import { written } from "./files.ts";

const emu = (inches: number): number => Math.round(inches * 914_400);
export const ink = (rgb: string): string => `<a:solidFill><a:srgbClr val="${rgb}"/></a:solidFill>`;

/** A text box 5 in wide on a pale fill of its own, holding the paragraphs. */
export const box = (
  id: number,
  y: number,
  h: number,
  paras: string,
  list: string = "<a:lstStyle/>",
): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Note ${id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${emu(1)}" y="${emu(y)}"/><a:ext cx="${emu(5)}" cy="${emu(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${ink("F4EBDD")}</p:spPr><p:txBody><a:bodyPr wrap="square"><a:noAutofit/></a:bodyPr>${list}${paras}</p:txBody></p:sp>`;

const TITLE_ONLY = '# slide · layout "Title Only"\ntitle: Evening round\n';

/** A new deck whose second slide is a title alone with its XML rewritten by `to`, opened. */
async function deckOf(to: (xml: string) => string): Promise<string> {
  const made = written("Round.pptx", new Uint8Array());
  rmSync(made);
  await ao("new", made);
  writeFileSync(join(`${made}.ao`, "slides/01a.md"), TITLE_ONLY);
  if ((await ao("save", made)).exit !== 0) throw new Error("the slide was not added");
  const bytes = partsRewritten(
    new Uint8Array(readFileSync(made)),
    (d) => (d.slides[1] === undefined ? [] : [d.slides[1].part]),
    to,
  );
  const file = written("Round again.pptx", bytes);
  if ((await ao("open", file)).exit !== 0) throw new Error("the deck does not open");
  return file;
}
/** That deck with a title alone on its second slide, and the shapes. */
export const withShapes = (shapes: string): Promise<string> =>
  deckOf((xml) => xml.replace("</p:spTree>", `${shapes}</p:spTree>`));

/** What the folder says of slide 2 and of the deck's usual colours, its anchors left out. */
export function said(file: string): string {
  const usual = readFileSync(join(`${file}.ao`, "deck.md"), "utf8").match(/^A text piece's words .*$/mu);
  const slide = readFileSync(slidePath(file, 2), "utf8");
  return `${usual?.[0] ?? ""}\n${slide}`.replace(/\{\w+\}/gu, "{}");
}
