// The lines of a slide's table on its line: `lines 1 pt 808080` on every side of every cell, the same ` between rows`
// alone, and `no lines`. A save writes each on every cell, the file's own form of PowerPoint's Borders; one taken off
// leaves the lines to the table's style; a table ruled in several looks shows them; a new table takes them too.
import { afterEach, describe, expect, it } from "vitest";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { ao, edit, reread } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const ROWS = [
  ["Kite", "Tails"],
  ["Sled", "None"],
  ["Rhomb", "Two"],
];
const table: GPiece = { kind: "table", name: "Table 2", box: box(1, 2, 6, 1.5), rows: ROWS };
const deck = (): Uint8Array => smallDeck("Kite tails", [{ layout: "Title Only", pieces: [titleOf("Tails"), table] }]);
const LINE = /^\{\w+\} table /u;
const TITLE = /^\{\w+\} title /u;

const lineOf = async (file: string, find = LINE): Promise<string> =>
  (await reread(file, 1)).split("\n").find((l) => find.test(l)) ?? "";
const cells = (file: string): string[] => deckPart(file, "/ppt/slides/slide1.xml").match(/<a:tc>[^]*?<\/a:tc>/gu) ?? [];

/** The table's line rewritten by `to`, saved, and read back in a copy opened anew. */
async function after(to: (line: string) => string, file = written("kite tails.pptx", deck())) {
  expect((await ao("open", file)).exit).toBe(0);
  edit(file, 1, LINE, (l) => {
    expect(to(l)).not.toBe(l);
    return to(l);
  });
  return { ...(await ao("save", file)), file, line: await lineOf(file) };
}
const plus = (fact: string) => (l: string): string => `${l} · ${fact}`;

describe("a table's lines, by its line", () => {
  it("are one width and colour on every side of its cells", async () => {
    const { exit, text, file, line } = await after(plus("lines 1.5 pt 808080"));
    expect(text).toContain("lines set to 1.5 pt 808080 on every side of its cells");
    expect(exit).toBe(0);
    expect(line).toContain(" · lines 1.5 pt 808080");
    const all = cells(file);
    expect(all).toHaveLength(6);
    for (const side of ["lnL", "lnR", "lnT", "lnB"])
      for (const c of all)
        expect(c).toMatch(new RegExp(`<a:${side} w="19050"[^>]*><a:solidFill><a:srgbClr val="808080"/></a:solidFill>`, "u"));
  });

  it("are drawn between its rows alone, in a colour of the theme", async () => {
    const { exit, file, line } = await after(plus("lines 1 pt accent1 between rows"));
    expect(exit).toBe(0);
    expect(line).toContain(" · lines 1 pt accent1 between rows");
    const [first, , , , , last] = cells(file);
    expect(first).toMatch(/<a:lnT [^>]*><a:noFill\/>[^]*<a:lnB [^>]*><a:solidFill><a:schemeClr val="accent1"\/>/u);
    expect(last).toMatch(/<a:lnT [^>]*><a:solidFill>[^]*<a:lnB [^>]*><a:noFill\/>/u);
    expect(first).toMatch(/<a:lnL [^>]*><a:noFill\/>/u);
  });

  it("go with their fact, and leave the table's style its own", async () => {
    const { file, line } = await after(plus("no lines"));
    expect(line).toContain(" · no lines");
    const back = await after((l) => l.replace(" · no lines", ""), file);
    expect(back.text).toContain("lines taken off: its table style's are drawn now");
    expect(back.exit).toBe(0);
    expect(back.line).not.toMatch(/lines/u);
    expect(cells(file).join("")).not.toMatch(/<a:ln[LRTB]\b/u);
  });

  it("keep to forms a save writes", async () => {
    const { exit, text } = await after(plus("lines 1 pt greyish"));
    expect(text).toContain('"greyish" is no colour: write six hex digits, or a theme colour such as accent1');
    expect(exit).toBe(1);
    const thin = await after(plus("lines grey"));
    expect(thin.text).toContain('"lines grey" is no form of a table\'s lines a save writes: write `lines 1 pt RRGGBB`');
    const wide = await after(plus("lines 9 pt 808080"));
    expect(wide.text).toContain('"lines 9 pt 808080": a line is from 0.25 to 6 pt wide');
  });

  it("may be written with a colon after their name", async () => {
    const { exit, line } = await after(plus("lines: 1 pt 808080"));
    expect(exit).toBe(0);
    expect(line).toMatch(/ · lines 1 pt 808080$/u);
  });

  it("stand round a row the same save adds", async () => {
    const file = written("kite tails.pptx", deck());
    expect((await ao("open", file)).exit).toBe(0);
    edit(file, 1, LINE, (l) => `${l} · lines 1 pt 808080 between rows`);
    edit(file, 1, /Rhomb/u, (l) => `${l}\n  | Delta | One |`);
    expect((await ao("save", file)).exit).toBe(0);
    expect(cells(file)).toHaveLength(8);
    expect(await lineOf(file)).toContain(" · lines 1 pt 808080 between rows");
  });
});

it("a table ruled by hand in two looks shows both, and one look typed takes their place", async () => {
  const two = partsRewritten(
    deck(),
    (d) => d.slides.map((s) => s.part),
    (xml) => {
      const ln = (side: string, w: number, rgb: string): string =>
        `<a:${side} w="${w}"><a:solidFill><a:srgbClr val="${rgb}"/></a:solidFill></a:${side}>`;
      let n = 0;
      return xml.replaceAll(/<a:tcPr[^>]*?(?:\/>|>)/gu, (m) => {
        n += 1;
        const own = n <= 2 ? ln("lnB", 25400, "1F4E79") : ln("lnB", 6350, "BFBFBF");
        return m.endsWith("/>") ? `${m.slice(0, -2)}>${own}</a:tcPr>` : `${m}${own}`;
      });
    },
  );
  const file = written("kite tails.pptx", two);
  expect(await lineOf(file)).toContain(" · lines 2 pt 1F4E79, 0.5 pt BFBFBF");
  const { exit, line } = await after((l) => l.replace(/lines 2 pt 1F4E79, 0.5 pt BFBFBF/u, "lines 0.5 pt BFBFBF"), file);
  expect(exit).toBe(0);
  expect(line).toContain(" · lines 0.5 pt BFBFBF");
});

it("a new table is ruled as its line says", async () => {
  const file = written("kite tails.pptx", smallDeck("Kite tails", [{ layout: "Title Only", pieces: [titleOf("Tails")] }]));
  expect((await ao("open", file)).exit).toBe(0);
  edit(file, 1, TITLE, (l) => `${l}\ntable · lines 0.5 pt BFBFBF between rows\n  | Kite | Tails |\n  | Sled | None |`);
  const { exit } = await ao("save", file);
  expect(exit).toBe(0);
  expect(await lineOf(file)).toContain(" · lines 0.5 pt BFBFBF between rows");
});
