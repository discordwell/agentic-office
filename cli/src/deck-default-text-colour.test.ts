// A free text box that states no colour takes it from the presentation's default text style, not from the master, and
// PowerPoint draws it black where that style names none. A deck ao new makes names the theme's text colour there, at
// each level; a deck whose style names none is read in black, and a save leaves its style and its box as they are.
import { readFileSync } from "node:fs";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { box, said, withShapes } from "./testing/planted-deck.ts";

afterEach(removeCopies);

const MAIN = "/ppt/presentation.xml" as PartName;
const STYLE = /<p:defaultTextStyle>[\s\S]*<\/p:defaultTextStyle>/u;
/** A size and a face at the first level and no colour, as a deck of an earlier ao has them. */
const COLOURLESS =
  '<p:defaultTextStyle><a:lvl1pPr><a:defRPr sz="1800" kern="1200"><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr></p:defaultTextStyle>';

const line = (words: string, level = 0): string =>
  `<a:p>${level === 0 ? "" : `<a:pPr lvl="${level}"/>`}<a:r><a:rPr lang="en-US"/><a:t>${words}</a:t></a:r></a:p>`;
const PLAIN = box(41, 2, 1.2, line("Cleat oiled") + line("hinges dry", 1));

/** An XML part of the file at `path`. */
function part(path: string, name: string): string {
  const opened = openPackage(new Uint8Array(readFileSync(path)), DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? partXml(opened.doc, name as PartName) : undefined;
  if (read?.ok !== true) throw new Error(`${name} does not read`);
  return read.xml.text;
}
const boxIn = (path: string): string =>
  /<p:sp><p:nvSpPr><p:cNvPr id="41"[\s\S]*?<\/p:sp>/u.exec(part(path, "/ppt/slides/slide2.xml"))?.[0] ?? "";

/** The deck with the box, its default text style naming no colour, opened. */
async function colourless(): Promise<string> {
  const bytes = partsRewritten(
    new Uint8Array(readFileSync(await withShapes(PLAIN))),
    () => [MAIN],
    (xml) => xml.replace(STYLE, `${COLOURLESS}`),
  );
  const file = written("Older.pptx", bytes);
  expect((await ao("open", file)).exit).toBe(0);
  return file;
}

describe("a free text box that states no colour", () => {
  it("is in the theme's text colour in a new deck, at each level", async () => {
    const file = await withShapes(PLAIN);
    const style = STYLE.exec(part(file, MAIN))?.[0] ?? "";
    const levels = [...style.matchAll(/<a:(lvl\dpPr)[\s\S]*?<\/a:\1>/gu)];
    expect(levels.map((m) => m[1])).toEqual([1, 2, 3, 4, 5, 6, 7, 8, 9].map((n) => `lvl${n}pPr`));
    for (const [xml] of levels)
      expect(xml).toContain('<a:solidFill><a:schemeClr val="tx1"/></a:solidFill>');
    expect(said(file)).toMatch(/words (?!000000)[0-9A-F]{6} on F4EBDD/u);
  });

  it("is read in black in a deck whose default text style names no colour", async () => {
    expect(said(await colourless())).toContain("words 000000 on F4EBDD");
  });

  it("stays as the file has it when a save writes another line of such a deck", async () => {
    const file = await colourless();
    const before = [part(file, MAIN), boxIn(file)];
    edit(file, 2, /Evening round/u, (l) => l.replace("Evening", "Morning"));
    const saved = await ao("save", file);
    expect(saved.exit, saved.text).toBe(0);
    expect(part(file, "/ppt/slides/slide2.xml")).toContain("Morning round");
    expect([part(file, MAIN), boxIn(file)]).toEqual(before);
  });
});
