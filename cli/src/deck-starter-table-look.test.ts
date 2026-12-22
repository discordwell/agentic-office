// A deck ao new makes has a table style of its own as its default: thin rules between the rows, none between the
// columns, a header in bold on the takeaway band's pale colour over a rule, and white under every row, so that a table
// on the dark closing slide reads too. A new table takes it. A deck somebody made keeps the default it has.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import type { PartName } from "@agentic-office/types";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck, partOf, slideXml } from "./testing/new-deck.ts";

afterEach(removeCopies);

const STYLES = "/ppt/tableStyles.xml";
const TABLE = ["  | Shelf | Jars |", "  | Plum | 14 |", "  | Quince | 9 |"];
const slide = (layout: string): string =>
  [`# slide · layout "${layout}"`, "title: Jars left in the cellar", "content:", ...TABLE].join("\n");

const styleOf = (file: string, n: number): string =>
  /<a:tableStyleId>([^<]*)<\/a:tableStyleId>/u.exec(slideXml(file, n))?.[1] ?? "none";
const defaultOf = (file: string): string => / def="([^"]*)"/u.exec(partOf(file, STYLES))?.[1] ?? "none";

/** One part of the deck's table style: its fill and its words' colour, by theme slot, and the edges with a line. */
function partLook(file: string, name: string): { fill: string; words: string; lines: string[] } {
  const xml = new RegExp(`<a:${name}>.*?</a:${name}>`, "su").exec(partOf(file, STYLES))?.[0] ?? "";
  const slot = (re: RegExp): string => re.exec(xml)?.[1] ?? "none";
  return {
    fill: slot(/<a:fill><a:solidFill><a:schemeClr val="(\w+)"/u),
    words: slot(/<\/a:fontRef><a:schemeClr val="(\w+)"/u),
    lines: [...xml.matchAll(/<a:(left|right|top|bottom|insideH|insideV)><a:ln w=/gu)].map((m) => m[1] ?? ""),
  };
}

describe("a table on a new deck", () => {
  it("is ruled between its rows alone, its words on white on the dark slide too", async () => {
    const { file } = await newDeck(slide("Title and Content"), slide("Closing"));
    expect({
      taken: [2, 3].map((n) => styleOf(file, n) === defaultOf(file)),
      rows: partLook(file, "wholeTbl"),
      header: partLook(file, "firstRow"),
      named: / · table style "([^"]*)"/u.exec(readFileSync(slidePath(file, 3), "utf8"))?.[1],
    }).toEqual({
      taken: [true, true],
      rows: { fill: "lt1", words: "dk1", lines: ["bottom", "insideH"] },
      header: { fill: "lt2", words: "dk2", lines: ["bottom"] },
      named: "Ruled Table - Accent 1",
    });
  });
});

describe("a table on a deck with a default style of its own", () => {
  it("takes that one, at the size and in the rows its words have", async () => {
    const own = "{3E8A61C7-94BD-4D12-A0F5-6C27B1E98D44}";
    const { file } = await newDeck();
    await ao("close", file);
    const bytes = partsRewritten(
      new Uint8Array(readFileSync(file)),
      () => [STYLES as PartName],
      // The deck's one style under another id, as another program's default would be.
      (xml) => xml.replace(/\{[0-9A-F-]{36}\}/gu, own),
    );
    writeFileSync(file, bytes);
    await ao("open", file);
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), `${slide("Title and Content")}\n`);
    await ao("save", file);
    const rows = [...slideXml(file, 2).matchAll(/<a:tr h="(\d+)"/gu)].map((m) => Number(m[1]));
    expect({
      table: styleOf(file, 2),
      still: defaultOf(file),
      sized: / sz="/u.test(/<a:tbl>.*<\/a:tbl>/su.exec(slideXml(file, 2))?.[0] ?? ""),
      low: rows.every((h) => h < 0.45 * 914_400),
    }).toEqual({ table: own, still: own, sized: false, low: true });
  });
});
