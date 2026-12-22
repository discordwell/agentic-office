// A look that sets a piece apart on purpose has no ⚑, and a ⚑ asks for no change its own edit did not call for.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import {
  box,
  type GPiece,
  type GRun,
  type GSlide,
  writePptx,
} from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck } from "./testing/small-deck.ts";

afterEach(removeCopies);

describe("what a ⚑ asks", () => {
  const BACK = "(delete this line to put it back)";

  const offers = (text: string): string[] =>
    text.split("\n").filter((l) => l.trim().startsWith("⚑") && l.endsWith(BACK));

  const THEME = {
    name: "Office",
    colors: {
      dk1: "000000",
      lt1: "FFFFFF",
      dk2: "44546A",
      lt2: "E7E6E6",
      accent1: "4472C4",
      accent2: "ED7D31",
      accent3: "A5A5A5",
      accent4: "FFC000",
      accent5: "5B9BD5",
      accent6: "70AD47",
      hlink: "0563C1",
      folHlink: "954F72",
    },
    major: "Calibri Light",
    minor: "Calibri",
  } as const;

  /** One slide whose content placeholder its author narrowed to make room for a card beside it. */
  const narrowed = (): Uint8Array =>
    writePptx({
      title: "Cider press",
      theme: THEME,
      sectionTitleSize: 40,
      slides: [
        {
          layout: "Title and Content",
          pieces: [
            {
              kind: "shape",
              name: "Title 1",
              ph: { type: "title", idx: 0 },
              body: { paras: [{ runs: [{ text: "Hollowmere press, first week" }] }] },
            },
            {
              kind: "shape",
              name: "Content 2",
              ph: { type: "obj", idx: 1 },
              box: box(0.92, 2.0, 5.5, 4.76),
              body: {
                paras: [
                  {
                    runs: [{ text: "Apples pressed over six days by the whole crew at the far barn" }],
                  },
                  { runs: [{ text: "Two presses shared by the crew" }] },
                ],
              },
            },
            {
              kind: "shape",
              name: "Rounded Rectangle 3",
              geom: "roundRect",
              box: box(7.0, 2.4, 4.4, 2.2),
              fill: { slot: "accent1" },
              body: { paras: [{ runs: [{ text: "312 crates", size: 28, bold: true }] }] },
            },
          ],
        },
      ],
      charts: [],
      media: [],
    });

  describe("a deck as it was opened", () => {
    it("offers to put back no piece's look or place, and a ⚑ line deleted there changes nothing", async () => {
      const file = written("Press.pptx", narrowed());
      await ao("open", file);
      const path = slidePath(file, 1);
      const opened = readFileSync(path, "utf8");
      writeFileSync(
        path,
        opened
          .split("\n")
          .filter((l) => !l.trim().startsWith("⚑ "))
          .join("\n"),
      );
      await ao("save", file);
      const now = await reread(file, 1);
      expect({
        offers: offers(opened),
        width: /\} content · x 0\.92 y 2\.00 w 5\.50 /u.test(now),
        over: now.includes("overlapping"),
      }).toEqual({ offers: [], width: true, over: false });
    });
  });

  /** A new deck whose slides are `slides`, each file's text in order, saved; the deck's path. */
  async function made(name: string, slides: readonly string[]): Promise<string> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    await ao("new", file);
    slides.forEach((s, i) =>
      writeFileSync(join(`${file}.ao`, "slides", `${String(i + 2).padStart(2, "0")}.md`), s),
    );
    const save = await ao("save", file);
    if (save.exit !== 0) throw new Error(save.text);
    return file;
  }

  /** Slide n's file with `edit` applied to its lines, saved: the receipt and the file after. */
  async function saved(
    file: string,
    n: number,
    edit: (lines: string[]) => string[],
  ): Promise<{ receipt: string; now: string }> {
    const path = slidePath(file, n);
    writeFileSync(path, edit(readFileSync(path, "utf8").split("\n")).join("\n"));
    const receipt = (await ao("save", file)).text;
    return { receipt, now: readFileSync(path, "utf8") };
  }

  describe("a free text box", () => {
    it("is measured against no size of the deck's big figures", async () => {
      const figure = (n: number): string =>
        [
          '# slide · layout "Title Only"',
          `title: Share ${n}`,
          `text box · x 0.90 y 2.10 w 11.50 h 3.00 · text 110 pt: ${n}7%`,
          "",
        ].join("\n");
      const file = await made("Loam.pptx", [figure(2), figure(3), figure(4)]);
      const { receipt, now } = await saved(file, 2, (ls) => [
        ...ls,
        "text box · x 0.90 y 5.30 w 11.50 h 1.20 · text 20 pt: Orders sent within a week, up from 19% last spring.",
      ]);
      expect({
        receipt: receipt.includes("class text is"),
        slide: now.includes("class text is"),
      }).toEqual({ receipt: false, slide: false });
    });

    it("left as it was gains no ⚑ when other boxes are set to one size", async () => {
      const small = (n: number): string =>
        [
          '# slide · layout "Title Only"',
          `title: Hive check ${n}`,
          `text box · x 0.80 y 2.00 w 6.00 h 1.00 · text ${n + 8} pt: Frames looked at: ${n * 3}`,
          `text box · x 0.80 y 6.00 w 6.00 h 0.40 · text ${n + 8} pt: From the keeper's log, week ${n}`,
          "",
        ].join("\n");
      const file = await made("Hives.pptx", [
        small(2),
        small(3),
        small(4),
        small(5),
        [
          '# slide · layout "Title Only"',
          "title: Next visits",
          "text box · x 0.80 y 2.00 w 3.50 h 2.00 · text 16 pt: Hive A: a new queen in May",
          "text box · x 4.80 y 2.00 w 3.50 h 2.00 · text 16 pt: Hive B: add a box",
          "",
        ].join("\n"),
      ]);
      const flags = (): string[] =>
        readFileSync(slidePath(file, 6), "utf8")
          .split("\n")
          .filter((l) => l.trim().startsWith("⚑"));
      const before = flags();
      for (const n of [2, 3, 4, 5])
        await saved(file, n, (ls) => ls.map((l) => l.replace(/ · text 1[0-3] pt/u, " · text 14 pt")));
      expect(flags()).toEqual(before);
    });
  });

  const LONG =
    "The retaining wall along the lower terrace (700 mm thick) leaves a 350 mm drainage gap behind it there";

  describe("a line's length", () => {
    it("asks for no words to be cut where a new line wraps among one-line siblings", async () => {
      const file = await made("Shed.pptx", [
        [
          '# slide · layout "Title and Content"',
          "title: Shed risks",
          "content:",
          "  • Rain gets in",
          "  • Door sticks",
          "  • Lock is old",
          "",
        ].join("\n"),
      ]);
      const { now } = await saved(file, 2, (ls) =>
        ls.flatMap((l) =>
          l.includes("Lock is old") ? [l, l.replace(/\{[a-z0-9]+\} • Lock is old/u, `• ${LONG}`)] : [l],
        ),
      );
      const flag = now.split("\n").find((l) => l.includes("takes 2 lines")) ?? "";
      expect({
        flagged: flag !== "",
        cut: /match their length|put the detail in the notes|fewer words/u.test(flag),
      }).toEqual({ flagged: true, cut: false });
    });
  });
});

describe("a free box's own look", () => {
  const THEME = {
    name: "Office",
    colors: {
      dk1: "000000",
      lt1: "FFFFFF",
      dk2: "23404A",
      lt2: "EEEEEE",
      accent1: "2B6F5E",
      accent2: "C46A1B",
      accent3: "777777",
      accent4: "5A4B8A",
      accent5: "A33B3B",
      accent6: "3B7DA3",
      hlink: "0563C1",
      folHlink: "954F72",
    },
    major: "Cambria",
    minor: "Calibri",
  } as const;

  const title = (run: GRun): GPiece => ({
    kind: "shape",
    name: "Title 1",
    ph: { type: "title", idx: 0 },
    body: { paras: [{ runs: [run] }] },
  });

  const words = (texts: readonly string[], run: Omit<GRun, "text">, align: "l" | "ctr", y = 2.1): GPiece => ({
    kind: "shape",
    name: "TextBox 2",
    textBox: true,
    box: box(0.9, y, 11.5, texts.length * 0.9),
    body: { paras: texts.map((text) => ({ runs: [{ ...run, text }], align })) },
  });

  const FIGURE = { size: 110, bold: true, color: { slot: "accent1" } } as const;

  const CAPTION = { size: 20, bold: false, color: { slot: "dk1" } } as const;

  /** Four slides of one big centred figure, with captions under each or none, one of three words set left, one odd one. */
  const deck = (captions: readonly string[]): string => {
    const figure = (head: string, text: string): GSlide => ({
      layout: "Title Only",
      pieces: [
        title({ text: head }),
        words([text], FIGURE, "ctr"),
        ...captions.map((c, i) => words([c], CAPTION, "l", 4.6 + i)),
      ],
    });
    const file = {
      title: "Skiffs",
      theme: THEME,
      sectionTitleSize: 40,
      slides: [
        figure("Skiffs out", "418"),
        figure("Cost of a skiff", "£9"),
        figure("Oars to hand", "6 to 4"),
        figure("Skiffs in repair", "17"),
        {
          layout: "Title Only",
          pieces: [
            title({ text: "Who rows" }),
            words(["Young.", "Early.", "Nearby."], { size: 44, bold: true, color: { slot: "dk2" } }, "l"),
          ],
        },
        {
          layout: "Title Only",
          pieces: [
            title({ text: "Where they row", color: { slot: "accent5" } }),
            words(["Upstream"], { size: 44, color: { rgb: "B03A2E" } }, "l"),
          ],
        },
      ],
      charts: [],
      media: [],
    } as const;
    return written("Skiffs.pptx", writePptx(file));
  };

  const flags = (text: string): string[] =>
    text
      .split("\n")
      .map((l) => l.trim())
      .filter((l) => /^⚑ .*(?:where the deck's |theme colour)/u.test(l));

  it.each([
    ["words set otherwise than the deck's big figures", []],
  ])("flags no colour, side or weight of %s", async (_, captions) => {
    const file = deck(captions);
    await ao("open", file);
    const files = [1, 2, 3, 4, 5].map((n) => readFileSync(slidePath(file, n), "utf8"));
    expect(files.flatMap(flags)).toEqual([]);
  });

  it("still flags a title in another colour than the deck's titles, and a colour outside the theme", async () => {
    const file = deck([]);
    await ao("open", file);
    expect(flags(readFileSync(slidePath(file, 6), "utf8"))).toEqual([
      expect.stringMatching(/^⚑ in colour accent5 where the deck's titles are in colour /u),
      expect.stringMatching(/^⚑ colour B03A2E, not a theme colour/u),
    ]);
  });
});

describe("bold as the deck's boxes are", () => {
  const PLAIN = "Lanterns go out at ten";

  /** Eight slides of two bold boxes and a plain one each. */
  function lanternDeck(): string {
    const slides = Array.from({ length: 8 }, (_, i): GSlide => ({
      layout: "Blank",
      pieces: [boxOf("Head", 0.6, `Lantern walk ${i + 1}`, { bold: true }), boxOf("Figure", 2, `${20 + i} lanterns lit`, { bold: true }), boxOf("Line", 3.4, PLAIN)],
    }));
    return written("Lanterns.pptx", smallDeck("Lanterns", slides));
  }

  const lineOf = (text: string, find: string): string => text.split("\n").find((l) => l.includes(find)) ?? "";

  describe("bold in a deck whose text boxes are mostly bold", () => {
    it("goes with its marks, and a new box has none of its own", async () => {
      const file = lanternDeck();
      await ao("open", file);
      edit(file, 3, /22 lanterns lit/u, (l) => l.replaceAll("**", ""));
      pieceAdded(file, 3, "text box · x 1.00 y 5.00 w 8.00 h 0.70: Bring a torch for the way home");
      pieceAdded(file, 3, "text box · x 1.00 y 6.00 w 8.00 h 0.70: **Dogs on leads**");
      expect(await ao("save", file)).toMatchObject({ exit: 0 });
      const after = await reread(file, 3);
      const shown = (find: string): boolean => lineOf(after, find).includes("**");
      expect(["Lantern walk 3", "22 lanterns lit", "Bring a torch", "Dogs on leads"].map(shown)).toEqual([true, false, false, true]);
    });
  });
});
