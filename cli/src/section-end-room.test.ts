// A page whose text ends a section run on from an earlier page, before the document's end, a page break or a heading
// that starts a new page, with at most two lines of room left in ao's layout: Word sets text a little longer and can
// carry the section's last entry onto a page of its own, so ao look names the page and how little makes room on it.
// A stand-in soffice draws the pages, a line every 20 pt from the top margin of an A4 page.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, removeCopies } from "./testing/files.ts";
import { drawing, PAGE_BREAK, para, table } from "./testing/toc.ts";
import { editStyles, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const GRAFTS = "Orchard grafts";
const CELLAR = "Cellar stores";
const STORE = "Apples wrapped in paper keep until spring";
const ADJ = ["amber", "bright", "copper", "dusky", "early", "frosty", "golden", "hardy"];
const FRUIT = ["pippin", "russet", "damson", "quince", "greengage", "medlar"];
/** 48 one-line entries, each with words of its own at its start and its end. */
const E = FRUIT.flatMap((f) => ADJ.map((a) => `${a} ${f} graft, kept by the ${a} ${f} pegs`));
const TOOL = ["ladder", "sieve", "pruner", "barrow", "trug", "rake"];
const DOOR = ["north", "south", "east", "west", "upper", "lower"];
const ROWS = DOOR.flatMap((d) => TOOL.map((t) => `${t} hung by the ${d} door, ${t} pegs`));

/** An entry's style, 6 pt after each. */
const ENTRY =
  '<w:style w:type="paragraph" w:styleId="Entry"><w:name w:val="Entry"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="120"/></w:pPr></w:style>';
/** A style with no space between its paragraphs. */
const TIGHT =
  '<w:style w:type="paragraph" w:styleId="Tight"><w:name w:val="Tight"/><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr></w:style>';
/** Heading 1 starts a new page by its style, as a catalogue's letters do; Heading 2 does not. */
const styled = (xml: string): string =>
  xml
    .replace(
      '<w:keepLines/><w:spacing w:before="360"',
      '<w:keepLines/><w:pageBreakBefore/><w:spacing w:before="360"',
    )
    .replace("</w:styles>", `${ENTRY}${TIGHT}</w:styles>`);

/** A file of these blocks, opened, then drawn as `pages` and looked at. */
async function looked(
  blocks: readonly string[],
  pages: readonly (readonly string[])[],
): Promise<{ readonly notes: string[]; readonly at: (words: string) => string }> {
  const file = wordFile("Orchard book.docx", blocks.join(""));
  editStyles(file, styled);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const lines = bodyLines(file);
  const at = (words: string): string =>
    /^\{([0-9a-z]{6})\}/u.exec(lines.find((l) => l.includes(words)) ?? "")?.[1] ?? "?";
  const look = await runAo(["look", file], drawing(pages));
  expect(look.exit).toBe(0);
  return { notes: look.text.split("\n").filter((l) => l.includes("of room left")), at };
}

const entries = (from: number, to: number): string[] =>
  E.slice(from, to).map((t) => para(t, "Entry"));
/** Page 1: the section's heading and ten entries; page 2: entries 10 to `to`, one a line. */
const twoPages = (to: number): string[][] => [[GRAFTS, ...E.slice(0, 10)], E.slice(10, to)];

describe("a page whose text ends a section with no room to spare", () => {
  it("is named before the document's end, with its section, its last entry and a way to make room", async () => {
    // 34 lines on page 2: under two lines of room above the bottom margin.
    const { notes, at } = await looked([para(GRAFTS, "Heading2"), ...entries(0, 44)], twoPages(44));
    expect(notes).toHaveLength(1);
    expect(notes[0]).toMatch(
      new RegExp(`^page 2: it ends the section \\{${at(GRAFTS)}\\} before the document's end`, "u"),
    );
    expect(notes[0]).toContain(`its last entry, {${at(E[43] ?? "")}}, onto a page of its own`);
    // The entries' space after is their style's, the whole document's: a hair of room on one page is not made with it.
    expect(notes[0]).toMatch(/: where the words are yours to cut, 1 line less on page 2 leaves it room\.$/u);
  });

  it("is named in a document with no heading by where its text runs to", async () => {
    const { notes } = await looked(entries(0, 44), [E.slice(0, 10), E.slice(10, 44)]);
    expect(notes).toHaveLength(1);
    expect(notes[0]).toMatch(/^page 2: its text runs to the document's end, with /u);
  });

  it("names space that a line on the page has of its own, and no other page's", async () => {
    const own = (l: string): string =>
      `<w:p><w:pPr><w:pStyle w:val="Tight"/><w:spacing w:after="80"/></w:pPr><w:r><w:t>${l}</w:t></w:r></w:p>`;
    const tight = (l: string): string => para(l, "Tight");
    const pages = [E.slice(0, 10), E.slice(10, 44)];
    const here = await looked(E.slice(0, 44).map((l, k) => (k === 3 || k === 20 ? own(l) : tight(l))), pages);
    expect(here.notes).toHaveLength(1);
    expect(here.notes[0]).toContain(
      `1 line less on page 2 leaves it room, or take space off lines there that have their own, as {${here.at(E[20] ?? "")}} has [4 pt after].`,
    );
    const elsewhere = await looked(E.slice(0, 44).map((l, k) => (k === 3 ? own(l) : tight(l))), pages);
    expect(elsewhere.notes).toHaveLength(1);
    expect(elsewhere.notes[0]).toMatch(/1 line less on page 2 leaves it room\.$/u);
  });

  it("names the lines of the page that a word or two less makes a line shorter, and no other page's", async () => {
    const wrapped = (t: string): string[] => [t.slice(0, t.lastIndexOf(" ")), t.slice(t.lastIndexOf(" ") + 1)];
    const drawn = (from: number, to: number, short: number): string[] =>
      E.slice(from, to).flatMap((t, k) => (from + k === short ? wrapped(t) : [t]));
    const { notes, at } = await looked(entries(0, 43), [drawn(0, 10, 3), drawn(10, 43, 20)]);
    expect(notes).toHaveLength(1);
    expect(notes[0]).toContain(
      `1 line less on page 2 leaves it room (a word or two less in {${at(E[20] ?? "")}} gives one).`,
    );
    expect(notes[0]).not.toContain(at(E[3] ?? ""));
  });

  it("is named before a heading that starts a new page, by its style or its own, and before a page break", async () => {
    const own = `<w:p><w:pPr><w:pStyle w:val="Heading2"/><w:pageBreakBefore/></w:pPr><w:r><w:t>${CELLAR}</w:t></w:r></w:p>`;
    for (const [next, said] of [
      [para(CELLAR, "Heading1"), "the next heading, which starts a new page"],
      [own, "the next heading, which starts a new page"],
      [`${PAGE_BREAK}${para(CELLAR, "Heading2")}`, "a page break"],
    ] as const) {
      const pages = [...twoPages(44), [CELLAR, STORE]];
      const { notes } = await looked(
        [para(GRAFTS, "Heading2"), ...entries(0, 44), next, para(STORE)],
        pages,
      );
      expect(notes).toHaveLength(1);
      expect(notes[0]).toMatch(new RegExp(`^page 2: .* before ${said}, with`, "u"));
    }
  });

  it("is not named with more than two lines of room, nor before a heading that only flows onto the next page", async () => {
    const roomy = await looked([para(GRAFTS, "Heading2"), ...entries(0, 42)], twoPages(42));
    expect(roomy.notes).toEqual([]);
    const flows = await looked(
      [para(GRAFTS, "Heading2"), ...entries(0, 44), para(CELLAR, "Heading2"), para(STORE)],
      [...twoPages(44), [CELLAR, STORE]],
    );
    expect(flows.notes).toEqual([]);
  });

  it("is not named where the section starts on that page, nor where a table's note names the page", async () => {
    const starts = await looked(
      [para(GRAFTS, "Heading2"), ...entries(0, 4), para(CELLAR, "Heading1"), ...entries(4, 37)],
      [
        [GRAFTS, ...E.slice(0, 4)],
        [CELLAR, ...E.slice(4, 37)],
      ],
    );
    expect(starts.notes).toEqual([]);
    // A table runs from page 1 onto page 2, where its first row does not repeat, and ends the document there.
    const tabled = await looked(
      [para(GRAFTS, "Heading2"), ...entries(0, 10), table(...ROWS.map((r) => para(r)))],
      [[GRAFTS, ...E.slice(0, 10), ...ROWS.slice(0, 2)], ROWS.slice(2, 36)],
    );
    expect(tabled.notes).toEqual([]);
  });
});
