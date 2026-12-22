// How a slide's words are set, on their piece's line: `centered`, `right-aligned`, `line 1.2`, `6 pt before` and `6 pt
// after`. A line shows each where its paragraphs have it otherwise than their layout gives it; one typed is set on every
// paragraph of the piece, one taken off goes, and the layout's own typed is taken, the line then stating none.
import { writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, reread, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, contentOf, deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const deck = (): Uint8Array =>
  smallDeck("Kite notes", [
    { layout: "Title and Content", pieces: [titleOf("Spools"), contentOf(["Tails go on last", "Two spools tangle"])] },
    { layout: "Title Only", pieces: [titleOf("Knots"), boxOf("Note 2", 2, "Fly at dusk")] },
  ]);
const TITLE = /^\{\w+\} title /u;
const CONTENT = /^\{\w+\} content /u;
const NOTE = /^\{\w+\} text box .*Fly at dusk/u;

/** The line of slide `n` that `find` matches in a copy opened anew. */
const lineOf = async (file: string, n: number, find: RegExp): Promise<string> =>
  (await reread(file, n)).split("\n").find((l) => find.test(l)) ?? "";

/** The first line of slide `n` that `find` matches with `to` made of it, saved, and read back in a copy opened anew. */
async function after(n: number, find: RegExp, to: (line: string) => string, file = written("kite notes.pptx", deck())) {
  expect((await ao("open", file)).exit).toBe(0);
  edit(file, n, find, (l) => {
    expect(to(l)).not.toBe(l);
    return to(l);
  });
  const said = await ao("save", file);
  return { ...said, file, line: await lineOf(file, n, find) };
}
/** A fact put after the line's box. */
const plus = (facts: string) => (l: string): string => l.replace(/( h \d+\.\d+)/u, `$1 · ${facts}`);
const paragraphs = (file: string, n: number): string[] =>
  deckPart(file, `/ppt/slides/slide${n}.xml`).match(/<a:p>[^]*?<\/a:p>/gu) ?? [];

describe("words set by their piece's line", () => {
  it("are centred, with their lines' spacing and the space after each paragraph", async () => {
    const { exit, text, file, line } = await after(1, CONTENT, plus("centered · line 1.2 · 6 pt after"));
    expect(text).toMatch(/words centered/u);
    expect(exit).toBe(0);
    expect(line).toContain(" · centered · line 1.2 · 6 pt after");
    const body = paragraphs(file, 1).filter((p) => /Tails|Two spools/u.test(p));
    expect(body).toHaveLength(2);
    for (const p of body) {
      expect(p).toMatch(/<a:pPr[^>]* algn="ctr"/u);
      expect(p).toContain('<a:lnSpc><a:spcPct val="120000"/></a:lnSpc>');
      expect(p).toContain('<a:spcAft><a:spcPts val="600"/></a:spcAft>');
    }
  });

  it("are set to the right in a text box, written `right`", async () => {
    const { exit, file, line } = await after(2, NOTE, plus("right · 4 pt before"));
    expect(exit).toBe(0);
    expect(line).toContain(" · right-aligned · 4 pt before");
    expect(paragraphs(file, 2).find((p) => p.includes("Fly at dusk"))).toMatch(/algn="r"/u);
  });

  it("go back to their layout's where the facts are taken off, and say which", async () => {
    const { file } = await after(1, CONTENT, plus("centered · line 1.2 · 6 pt after"));
    const back = await after(1, CONTENT, (l) => l.replace(" · centered · line 1.2 · 6 pt after", ""), file);
    expect(back.text).toMatch(/centered taken off: "left-aligned", its layout's, holds now/u);
    expect(back.exit).toBe(0);
    expect(back.line).not.toMatch(/centered|line \d|pt after/u);
    expect(deckPart(file, "/ppt/slides/slide1.xml")).not.toMatch(/algn="ctr"|val="120000"|val="600"/u);
  });

  it("take an alignment that is their layout's own, and state none", async () => {
    const { file } = await after(1, TITLE, plus("right-aligned"));
    const { exit, text, line } = await after(1, TITLE, (l) => l.replace("right-aligned", "left"), file);
    expect(text).toContain("words left-aligned, as its layout has it, so its line states none");
    expect(exit).toBe(0);
    expect(line).not.toMatch(/left-aligned|right-aligned/u);
    // One the file has already asks nothing.
    const same = await after(1, TITLE, plus("left-aligned"));
    expect(same.text).toContain("already holds what each changed line asks");
    expect(same.exit).toBe(0);
  });

  it("keep a spacing no save writes, which the line's words name", async () => {
    const { exit, text } = await after(1, CONTENT, plus("line 18 pt"));
    expect(text).toContain('"line 18 pt" is none a save writes: a line\'s spacing is a multiple of single spacing, as `line 1.2`');
    expect(exit).toBe(1);
  });
});

it("a line shows how its words are set where their layout has it otherwise, and nowhere else", async () => {
  const set = partsRewritten(
    deck(),
    (d) => [d.slides[0]?.part].filter((p) => p !== undefined),
    (xml) =>
      xml.replaceAll(/<a:p>(?=<a:r>(?:(?!<\/a:p>)[^])*(?:Tails|Two spools))/gu, '<a:p><a:pPr algn="r"><a:lnSpc><a:spcPts val="1800"/></a:lnSpc></a:pPr>'),
  );
  const file = written("kite notes.pptx", set);
  expect(await lineOf(file, 1, CONTENT)).toContain(" · right-aligned · line exactly 18 pt");
  expect(await lineOf(file, 1, TITLE)).not.toMatch(/aligned|centered|line \d|pt (?:before|after)/u);
});

it("a new text box's and a new slide's words are set as their lines say", async () => {
  const file = written("kite notes.pptx", deck());
  expect((await ao("open", file)).exit).toBe(0);
  edit(file, 2, NOTE, (l) => `${l}\ntext box · x 1.00 y 4.00 w 7.00 h 0.60 · centered · line 1.1: Wind in by eight`);
  const fresh = '# slide · layout "Title and Content"\ntitle · centered: Lines\ncontent · 6 pt after:\n  - Wax each line\n  - Wind in the spool\n';
  writeFileSync(slidePath(file, 2).replace(/02-[^/]*$/u, "02a.md"), fresh);
  const said = await ao("save", file);
  expect(said.exit).toBe(0);
  expect(await lineOf(file, 2, /Wind in by eight/u)).toContain(" · centered · line 1.1");
  expect(await lineOf(file, 3, TITLE)).toContain(" · centered");
  expect(await lineOf(file, 3, CONTENT)).toContain(" · 6 pt after");
});
