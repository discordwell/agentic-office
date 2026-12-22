// Links on a slide's words, written, led elsewhere and taken off by the words' line in the deck's folder: in text,
// titles, shapes, table cells and notes, on lines the slide has and on new ones.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { linkDeck, slideLinks } from "./testing/link-deck.ts";

afterEach(removeCopies);

const SITE = "https://pebblewharf.example";
const HAD: readonly [string, string][] = [
  ["the tide table", `${SITE}/tides`],
  ["The harbour map", `${SITE}/map`],
  ["the same map", `${SITE}/map`],
  ["the plan", "slide2.xml"],
  ["Rounded Rectangle 4", `${SITE}/crew`],
  ["Picture 6", `${SITE}/crew`],
];
/** The links the deck came with, one of them led elsewhere, or gone for null. */
const but = (words: string, to: string | null): [string, string][] =>
  HAD.flatMap(
    ([w, t]) => (w !== words ? [[w, t]] : to === null ? [] : [[w, to]]) as [string, string][],
  );
/** Slide 1's links beside the ones the deck came with. */
const added = (file: string, n = 1): [string, string][] =>
  slideLinks(file, n).filter(([w]) => !HAD.some(([had]) => had === w));

async function opened(): Promise<string> {
  const file = linkDeck("Open days.pptx");
  await ao("open", file);
  return file;
}

/** The deck with words of slide n's line rewritten, saved. */
async function saved(
  from: string,
  to: string,
  n = 1,
): Promise<{ file: string; exit: number; text: string }> {
  const file = await opened();
  edit(file, n, new RegExp(from.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&"), "u"), (l) =>
    l.replace(from, to),
  );
  return { file, ...(await ao("save", file)) };
}

describe("a link on a slide's words", () => {
  it("leads to the address its line now gives, and no other link moves", async () => {
    const s = await saved(`${SITE}/tides`, `${SITE}/tide-times`);
    expect(s.exit, s.text).toBe(0);
    expect(slideLinks(s.file, 1)).toEqual(but("the tide table", `${SITE}/tide-times`));
    expect(s.text).toContain(`the link on "the tide table": ${SITE}/tides → ${SITE}/tide-times`);
  });

  it("moves alone where another link leads to the same address", async () => {
    const s = await saved(`[The harbour map](${SITE}/map)`, `[The harbour map](${SITE}/new-map)`);
    expect(s.exit, s.text).toBe(0);
    expect(slideLinks(s.file, 1)).toEqual(but("The harbour map", `${SITE}/new-map`));
  });

  it("is made on plain words of a line, to an address, a mail address or a slide the deck shows", async () => {
    const s = await saved(
      "Plain words with no link",
      `Plain [words](${SITE}/words), [write](mailto:crew@pebblewharf.example) or [turn on](slide2.xml)`,
    );
    expect(s.exit, s.text).toBe(0);
    expect(added(s.file)).toEqual([
      ["words", `${SITE}/words`],
      ["write", "mailto:crew@pebblewharf.example"],
      ["turn on", "slide2.xml"],
    ]);
    expect(await reread(s.file, 1)).toContain(
      `Plain [words](${SITE}/words), [write](mailto:crew@pebblewharf.example) or [turn on](slide2.xml)`,
    );
  });

  it("is taken off by its words written plain, which stay", async () => {
    const s = await saved(`[the tide table](${SITE}/tides)`, "the tide table");
    expect(s.exit, s.text).toBe(0);
    expect(slideLinks(s.file, 1)).toEqual(but("the tide table", null));
    expect(await reread(s.file, 1)).toContain("• Read the tide table before you sail\n");
    expect(s.text).toContain(`the link on "the tide table", to ${SITE}/tides, taken off`);
  });

  it("changes with the words of its line in one save", async () => {
    const s = await saved(
      `Read [the tide table](${SITE}/tides) before you sail`,
      `Read [the **new** tide table](${SITE}/tide-times) before you leave`,
    );
    expect(s.exit, s.text).toBe(0);
    expect(await reread(s.file, 1)).toMatch(
      /Read \[the \*\*new\*\* tide table\]\(https:\/\/pebblewharf\.example\/tide-times\) before you leave\n/u,
    );
  });

  it("is made in a title, a shape, a table's cell and new row, and the notes", async () => {
    const file = await opened();
    edit(file, 1, /Open days at Pebble Wharf/u, (l) =>
      l.replace("Pebble Wharf", `[Pebble Wharf](${SITE})`),
    );
    edit(file, 1, /: Book a boat$/u, (l) => l.replace("a boat", `[a boat](${SITE}/boats)`));
    edit(file, 1, /Say where the table is/u, (l) =>
      l.replace("the table", `[the table](${SITE}/table)`),
    );
    edit(
      file,
      2,
      /The first open day/u,
      (l) =>
        `${l.replace("The first", `[The first](${SITE}/first)`)}\n  | June | [The second](${SITE}/second) |`,
    );
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(added(file)).toEqual([
      ["Pebble Wharf", SITE],
      ["a boat", `${SITE}/boats`],
    ]);
    expect(slideLinks(file, 2)).toEqual([
      ["The first", `${SITE}/first`],
      ["The second", `${SITE}/second`],
    ]);
    expect(slideLinks(file, 1, "notes")).toEqual([["the table", `${SITE}/table`]]);
    expect(await reread(file, 1)).toContain(`Say where [the table](${SITE}/table) is`);
  });

  it("is made on a new line and in a new text box", async () => {
    const file = await opened();
    edit(file, 1, /Plain words/u, (l) => `${l}\n  • Ask [the crew](${SITE}/ask) first`);
    pieceAdded(
      file,
      1,
      `text box · x 5.00 y 6.90 w 4.00 h 0.40: See [the quay](${SITE}/quay) here`,
    );
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(added(file)).toEqual([
      ["the crew", `${SITE}/ask`],
      ["the quay", `${SITE}/quay`],
    ]);
  });

  it("is made in a paragraph a cell's line adds, whose other paragraphs keep theirs", async () => {
    const file = await opened();
    const cell = `[The first](${SITE}/first) open day`;
    edit(file, 2, /The first open day/u, (l) => l.replace("The first open day", cell));
    expect((await ao("save", file)).exit).toBe(0);
    edit(file, 2, /open day/u, (l) =>
      l.replace(cell, `${cell} ¶ [The log](${SITE}/log) says when`),
    );
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(slideLinks(file, 2)).toEqual([
      ["The first", `${SITE}/first`],
      ["The log", `${SITE}/log`],
    ]);
  });

  it("is made on a new slide's title, text, table and notes", async () => {
    const file = await opened();
    writeFileSync(
      join(`${file}.ao`, "slides", "01a.md"),
      `# slide · layout "Title and Content"\ntitle: Where to [book](${SITE}/book)\ncontent:\n  Boats on [the boat page](${SITE}/boats)\ntable · x 1.00 y 5.00 w 8.00 h 1.50\n  | Name | Page |\n  | Rafts | [rafts](${SITE}/rafts) |\nnotes:\n  See [the log](${SITE}/log)\n`,
    );
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(slideLinks(file, 2)).toEqual([
      ["book", `${SITE}/book`],
      ["the boat page", `${SITE}/boats`],
      ["rafts", `${SITE}/rafts`],
    ]);
    expect(slideLinks(file, 2, "notes")).toEqual([["the log", `${SITE}/log`]]);
  });
});

describe("a link to a slide by its place in the deck", () => {
  for (const [typed, part] of [
    ["slide 2", "slide2.xml"],
    ["#1", "slide1.xml"],
    ["#slide-2", "slide2.xml"],
  ] as const)
    it(`leads to that slide where the line says \`${typed}\``, async () => {
      const s = await saved("Plain words with no link", `Plain words with [no link](${typed})`);
      expect(s.exit, s.text).toBe(0);
      expect(added(s.file)).toEqual([["no link", part]]);
      expect(await reread(s.file, 1)).toContain(`• Plain words with [no link](${part})\n`);
    });

  it("is refused past the deck's last slide, with how many it has", async () => {
    const s = await saved("Plain words with no link", "Plain words with [no link](slide 40), and more");
    expect(s.exit).toBe(1);
    expect(s.text).toMatch(/the link on "no link": "slide 40" is no slide of this deck, which has \d+\n/u);
    expect(slideLinks(s.file, 1)).toEqual(HAD);
  });
});

describe("a link to no whole address", () => {
  it("is left out and named with what to write, and the line's other edits are written", async () => {
    const s = await saved(
      "Plain words with no link",
      "Plain words with [a link](pebblewharf.example), and more",
    );
    expect(s.exit).toBe(1);
    expect(s.text).toContain(
      'the link on "a link": "pebblewharf.example" is no whole address. Write one such as https://…',
    );
    expect(slideLinks(s.file, 1)).toEqual(HAD);
    expect(await reread(s.file, 1)).toContain("• Plain words with a link, and more\n");
  });

  it("leaves the link its words had, beside the line's other edits", async () => {
    const s = await saved(
      `Read [the tide table](${SITE}/tides) before you sail`,
      "Read [the tide table](tides) before you leave",
    );
    expect(s.exit).toBe(1);
    expect(s.text).toContain('the link on "the tide table": "tides" is no whole address');
    expect(slideLinks(s.file, 1)).toEqual(HAD);
    expect(await reread(s.file, 1)).toContain(
      `Read [the tide table](${SITE}/tides) before you leave`,
    );
  });

  it("alone on its line writes nothing, and the line stays as it was typed", async () => {
    const s = await saved("Plain words with no link", "Plain words with [no link](nolink)");
    expect(s.exit).not.toBe(0);
    expect(s.text).toContain('"nolink", which is no whole address');
    expect(slideLinks(s.file, 1)).toEqual(HAD);
    expect(readFileSync(slidePath(s.file, 1), "utf8")).toContain("[no link](nolink)");
  });

  it("on a card a save composes is left out and said, and its next line makes it", async () => {
    const file = await opened();
    writeFileSync(
      join(`${file}.ao`, "slides", "01a.md"),
      `# slide · layout "Title Only"\ntitle: Boats\npieces · row · x 1.00 y 2.00 w 11.00 h 2.50\n  - heading: Rafts\n    text: Read [the page](${SITE}/rafts)\n  - heading: Punts\n    text: Ask at the quay\n`,
    );
    const s = await ao("save", file);
    expect(s.exit).toBe(1);
    expect(s.text).toContain(
      'the link on "the page": a new piece\'s words are written without links',
    );
    expect(slideLinks(file, 2)).toEqual([]);
    edit(file, 2, /Read the page/u, (l) => l.replace("the page", `[the page](${SITE}/rafts)`));
    const next = await ao("save", file);
    expect(next.exit, next.text).toBe(0);
    expect(slideLinks(file, 2)).toEqual([["the page", `${SITE}/rafts`]]);
  });
});
