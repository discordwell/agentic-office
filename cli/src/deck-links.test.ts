// A link on a slide's words or a piece is written, led elsewhere or taken off by its line, to a page or to a slide
// that is there.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { linkDeck, slideLinks } from "./testing/link-deck.ts";
import { deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

describe("on words", () => {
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
  });

  describe("a link to no whole address", () => {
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
  });
});

describe("to a slide the save deletes", () => {
  const TO_FERNS = { link: { slide: 2 } };

  /** Three slides, the second with a piece whose words lead to the third, open. */
  async function mosses(piece: GPiece): Promise<string> {
    const file = written(
      "Moss.pptx",
      smallDeck("Moss", [
        { layout: "Title Only", pieces: [titleOf("Walls")] },
        { layout: "Title Only", pieces: [titleOf("Mosses"), piece] },
        { layout: "Title Only", pieces: [titleOf("Ferns")] },
      ]),
    );
    expect((await ao("open", file)).exit).toBe(0);
    return file;
  }

  /** The lines of slide 2's piece, from its first to its last. */
  function linesOf(file: string, kind: string): { readonly at: number; readonly lines: string[]; readonly block: string[] } {
    const lines = readFileSync(slidePath(file, 2), "utf8").trimEnd().split("\n");
    const at = lines.findIndex((l) => l.includes(`} ${kind}`));
    const end = lines.findIndex((l, i) => i > at && !l.startsWith("  "));
    return { at, lines, block: lines.slice(at, end < 0 ? lines.length : end) };
  }

  const lower = (l: string, i: number): string => (i === 0 ? l.replace(/ y [\d.]+/u, " y 5.00") : l);

  const links = (file: string, n: number): number => deckPart(file, `/ppt/slides/slide${n}.xml`).split("hlinkClick").length - 1;

  const words = (file: string, n: number): string => [...deckPart(file, `/ppt/slides/slide${n}.xml`).matchAll(/<a:t>([^<]*)/gu)].map((m) => m[1]).join("");

  describe("a line whose words lead to a slide the same save deletes", () => {
    const WALLS: GPiece = {
      kind: "shape",
      name: "TextBox 2",
      textBox: true,
      box: box(1, 2, 7, 1.6),
      body: { paras: [{ runs: [{ text: "Damp walls" }] }, { runs: [{ text: "Moss, then " }, { text: "the ferns", ...TO_FERNS }, { text: " in June" }] }, { runs: [{ text: "Dry walls" }] }] },
    };
    it.each([
      ["moved before another", (l: readonly string[]) => [l[1], l[0], l[2]], ["Moss, then the ferns in June", "Damp walls", "Dry walls"]],
      ["moved after another", (l: readonly string[]) => [l[0], l[2], l[1]], ["Damp walls", "Dry walls", "Moss, then the ferns in June"]],
      ["worded anew beside its link", (l: readonly string[]) => [l[0], l[1]?.replace("in June", "in July"), l[2]], ["Damp walls", "Moss, then the ferns in July", "Dry walls"]],
      ["worded anew in its link", (l: readonly string[]) => [l[0], l[1]?.replace("the ferns", "tall ferns"), l[2]], ["Damp walls", "Moss, then tall ferns in June", "Dry walls"]],
    ])("is written without the link, %s", async (_, change, paras) => {
      const file = await mosses(WALLS);
      const { at, lines, block } = linesOf(file, "text box");
      const own = block.filter((l) => /^ {2}(?:[•–] )?\{/u.test(l));
      expect(own).toHaveLength(3);
      expect(own[1]).toMatch(/\[the ferns\]\(slide3\.xml\)/u);
      const kept = block.filter((l) => !own.includes(l));
      writeFileSync(slidePath(file, 2), `${lines.toSpliced(at, block.length, ...kept, ...change(own).map((l) => l ?? "")).join("\n")}\n`);
      rmSync(slidePath(file, 3));
      const s = await ao("save", file);
      expect(s.exit, s.text).toBe(0);
      expect(s.text).toContain("- the link on slide 2 to slide 3");
      const now = [...deckPart(file, "/ppt/slides/slide2.xml").matchAll(/<a:p>.*?<\/a:p>/gsu)].map((m) => [...m[0].matchAll(/<a:t>([^<]*)/gu)].map((t) => t[1]).join(""));
      expect(now.slice(-3)).toEqual(paras);
      expect(links(file, 2)).toBe(0);
      expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    });

    it("is copied without the link, in the save that deletes the slide", async () => {
      const file = await mosses(WALLS);
      const { block } = linesOf(file, "text box");
      writeFileSync(slidePath(file, 1), `${readFileSync(slidePath(file, 1), "utf8").trimEnd()}\n${block.map(lower).join("\n")}\n`);
      rmSync(slidePath(file, 3));
      const s = await ao("save", file);
      expect(s.exit, s.text).toBe(0);
      expect([words(file, 1).includes("Moss, then the ferns in June"), links(file, 1), links(file, 2)]).toEqual([true, 0, 0]);
      expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    });
  });
});
