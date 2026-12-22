// A deck's own ways are no faults: ao asks nothing of what it came with, and holds what a save adds to the deck's
// ways, not to its own.
import { copyFileSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, type GPiece, type GSlide, writePptx } from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";

afterEach(removeCopies);

describe("a small unevenness it came with", () => {
  const THEME = {
    name: "Office",
    colors: {
      dk1: "000000",
      lt1: "FFFFFF",
      dk2: "44546A",
      lt2: "E7E6E6",
      accent1: "1F5C8A",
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

  const title = (n: number, up = 0): GPiece => ({
    kind: "shape",
    name: "Title 1",
    ph: { type: "title", idx: 0 },
    ...(up === 0 ? {} : { box: box(0.92, 0.4 - up, 11.5, 1.45) }),
    body: { paras: [{ runs: [{ text: `Reed cutting ${n}` }] }] },
  });

  /** `id`: its shape id, which its name ends with. */
  const textBox = (id: number, at: readonly [number, number, number, number], lines: readonly string[], size: number, dash = false): GPiece => ({
    kind: "shape",
    name: `TextBox ${id}`,
    textBox: true,
    box: box(...at),
    body: {
      paras: lines.map((text) => ({
        runs: [{ text, size }],
        ...(dash ? { bullet: { char: "–" } } : {}),
      })),
    },
  });

  /** Two lines of plain words high on the slide and one at its foot, as every slide of the deck has. */
  const plain = (): GPiece[] => [
    textBox(2, [0.92, 2.1, 6, 0.9], ["Two punts went out", "Both came back full"], 18),
    textBox(3, [0.92, 6.2, 6, 0.5], ["Counted at the staithe"], 18),
  ];

  const dashes = (): GPiece => textBox(4, [0.92, 3.4, 6, 1.4], ["Bundles tied", "Bundles stacked", "Bundles sold"], 18, true);

  const slides = (): GSlide[] =>
    [
      [title(1), ...plain()],
      [title(2), ...plain(), dashes()],
      [title(3), ...plain(), dashes()],
      [title(4, 0.35), ...plain()],
      [title(5), ...plain(), textBox(4, [7.5, 2.1, 5, 1.6], ["Eel traps are counted apart"], 10)],
      // The words of its second box run over the box under it.
      [title(6), ...plain(), textBox(4, [0.92, 5.8, 6, 0.5], ["Dredger back in May", "Tow path shut"], 18)],
    ].map((pieces) => ({ layout: "Title Only", pieces }));

  const deck = (): Uint8Array =>
    writePptx({ title: "Reed", theme: THEME, sectionTitleSize: 40, slides: slides(), charts: [], media: [] });

  const opened = async (): Promise<string> => {
    const file = written("Reed.pptx", deck());
    expect((await ao("open", file)).exit).toBe(0);
    return file;
  };

  const flagsOn = (file: string, n: number): string[] =>
    readFileSync(slidePath(file, n), "utf8")
      .split("\n")
      .flatMap((l) => (l.trim().startsWith("⚑") ? [l.trim().replace(/\{[a-z0-9]+\}/gu, "{}")] : []));

  const deckMd = (file: string): string => readFileSync(join(`${file}.ao`, "deck.md"), "utf8");

  /** deck.md's lines of the deck's own habits. */
  const habits = (file: string): string[] => deckMd(file).split("\n").filter((l) => /^- .*: (?:once|twice|\d+ times), on slides? /u.test(l));

  const DASH = `a "–" bullet where the deck's other text boxes have no bullet`;

  it("says a deck's own habits once in deck.md, on no piece, and keeps the ⚑ of words over other words", async () => {
    const file = await opened();
    expect(habits(file)).toEqual([
      `- ${DASH}: 6 times, on slides 2 and 3`,
      "- up to 0.35 in off the place or size its layout, or the deck's other slides, give it: once, on slide 4",
      "- words of 10 pt with room to grow: once, on slide 5",
    ]);
    expect(deckMd(file)).toContain("leave each as it is unless the request asks for it");
    expect([1, 2, 3, 4, 5].map((n) => flagsOn(file, n))).toEqual([[], [], [], [], []]);
    expect(flagsOn(file, 6)).toEqual([
      expect.stringMatching(/^⚑ overflows by /u),
      expect.stringMatching(/^⚑ in front of text box /u),
    ]);
  });

  it("holds a new line of a dash list to the lines beside it, and flags a new box as it flags any", async () => {
    const file = await opened();
    edit(file, 2, /– Bundles sold$/u, (l) => `${l}\n  – Bundles lost`);
    pieceAdded(file, 1, "text box · x 7.50 y 2.10 w 5.00 h 1.60 · words B03A2E on FFFFFF: Wherry hired for the week");
    const s = await ao("save", file);
    expect(s.exit).toBe(0);
    expect(flagsOn(file, 2)).toEqual([]);
    expect(flagsOn(file, 1)).toEqual([expect.stringMatching(/^⚑ colour B03A2E, not a theme colour/u)]);
    expect(habits(file)).toContain(`- ${DASH}: 6 times, on slides 2 and 3`);
  });

  it("takes back the ⚑ of a piece whose change is undone", async () => {
    const file = await opened();
    edit(file, 5, /Eel traps/u, (l) => l.replace("Eel traps are counted apart", "Eel traps are counted on their own"));
    expect((await ao("save", file)).exit).toBe(0);
    expect(flagsOn(file, 5)).toEqual([expect.stringMatching(/^⚑ text 10 pt with room to grow/u)]);
    expect((await ao("undo", file)).exit).toBe(0);
    expect(flagsOn(file, 5)).toEqual([]);
    expect(habits(file)).toContain("- words of 10 pt with room to grow: once, on slide 5");
  });

  it("copies a slide with its habits as they are, though the copy's pieces have their ⚑", async () => {
    const file = await opened();
    copyFileSync(slidePath(file, 4), join(`${file}.ao`, "slides", "04a.md"));
    const s = await ao("save", file);
    expect(s.text).not.toMatch(/put back|added and deleted lines/u);
    expect(s.exit).toBe(0);
    const titles = [4, 5].map((n) => /^\{[a-z0-9]+\} title · (x \S+ y \S+)/mu.exec(readFileSync(slidePath(file, n), "utf8"))?.[1]);
    expect(titles).toEqual(["x 0.92 y 0.05", "x 0.92 y 0.05"]);
    expect(flagsOn(file, 4)).toEqual([]);
    expect(flagsOn(file, 5)[0]).toMatch(/^⚑ 0\.35 in above its place/u);
  });
});

describe("what one save adds", () => {
  const titled = (title: string, ...lines: string[]): string =>
    ['# slide · layout "Title Only"', `title: ${title}`, ...lines].join("\n");

  const listed = (title: string, ...points: string[]): string =>
    titled(title, "text box · x 0.90 y 2.00 w 7.00 h 1.50 · text 18 pt", ...points.map((p) => `  • ${p}`));

  const compared = (text: string): string[] =>
    text.split("\n").flatMap((l) => /⚑ .*(?:where the deck's|its place \(|put it back).*/u.exec(l)?.[0] ?? []);

  const onSlides = (file: string, ...slides: number[]): string[] =>
    slides.flatMap((n) => compared(readFileSync(slidePath(file, n), "utf8")));

  it("asks no bullet of a caption that one save adds with lists on other slides", async () => {
    const { file, saved } = await newDeck(
      titled("The kiln shed", "text box · x 0.90 y 5.80 w 8.00 h 0.50 · text 18 pt: The north wall is thicker to hold the heat."),
      listed("What is stacked", "Bowls on the low shelf", "Jugs on the high one"),
      listed("What is left", "Two crates of tiles", "One crate of lids"),
    );
    expect(saved).toMatch(/^Saved/mu);
    expect([...compared(saved), ...onSlides(file, 2, 3, 4)]).toEqual([]);
  });

  it("holds no words of a save to the size, side and place of the others it adds", async () => {
    const words = (title: string, facts: string): string =>
      ['# slide · layout "Title and Content"', `title: ${title}`, `content${facts}`, "  • Stack the low shelf first", "  • Leave a hand between the pots"].join("\n");
    const set = " · x 1.50 y 2.40 w 8.00 h 3.00 · text 20 pt · centered";
    const { file, saved } = await newDeck(words("Bowls", set), words("Jugs", set), words("Tiles", set), words("Lids", ":"));
    expect(saved).toMatch(/^Saved/mu);
    expect([...compared(saved), ...onSlides(file, 5)]).toEqual([]);
  });
});

describe("a body's own size", () => {
  const SLIDE = [
    '# slide · layout "Title and Content"',
    "title: Why the bakery moves",
    "content:",
    "  Two ovens share one narrow yard",
    "  The lease on the older unit ends next spring",
    "text box · x 1.00 y 6.40 w 6.00 h 0.40: A note set apart",
    "",
  ].join("\n");

  /** A save's last lines: the faults new since ao open, or none. */
  const lastLines = (text: string): string[] => {
    const at = text.indexOf("Faults new since ao open");
    return at < 0 ? [] : text.slice(at).split("\n").slice(1);
  };

  /**
   * A new deck whose second slide's body placeholder sets 20 pt in its own list style, opened afresh; then that slide
   * copied as a new slide by its file, and saved: the copy's save, and the deck.
   */
  async function ownList(): Promise<{
    readonly copied: { exit: number; text: string };
    readonly file: string;
  }> {
    const made = written("Body style.pptx", new Uint8Array());
    rmSync(made);
    await ao("new", made);
    writeFileSync(join(`${made}.ao`, "slides/01a.md"), SLIDE);
    if ((await ao("save", made)).exit !== 0) throw new Error("the slide was not added");
    const own = '<a:lstStyle><a:lvl1pPr><a:defRPr sz="2000"/></a:lvl1pPr></a:lstStyle>';
    const bytes = partsRewritten(
      new Uint8Array(readFileSync(made)),
      (d) => (d.slides[1] === undefined ? [] : [d.slides[1].part]),
      (xml) => {
        const at = xml.indexOf('idx="1"');
        const end = xml.indexOf("</p:sp>", at);
        if (at < 0 || end < 0) throw new Error("the slide has no body placeholder");
        const sp = xml.slice(at, end);
        const next = sp.includes("<a:lstStyle/>")
          ? sp.replace("<a:lstStyle/>", own)
          : sp.replace(/(<a:bodyPr\b[^>]*\/>|<\/a:bodyPr>)/u, `$1${own}`);
        return xml.slice(0, at) + next + xml.slice(end);
      },
    );
    const file = written("Body style again.pptx", bytes);
    if ((await ao("open", file)).exit !== 0) throw new Error("the deck does not open");
    copyFileSync(slidePath(file, 2), join(`${file}.ao`, "slides", "02a.md"));
    return { copied: await ao("save", file), file };
  }

  const UNDER =
    /: text (\d+(?:\.\d+)?) pt, under the (\d+(?:\.\d+)?) pt of its placeholder's body(?:: (?:its last (?:\d+ paragraphs|paragraph) on another slide,? |a larger box, or part of its words on another slide, )keeps? that size|, at which its words fit: delete `text \1 pt` from its line)$/u;

  describe("body text set under its placeholder's size", () => {
    it("is not named on a slide whose placeholder sets its body's size in its own list style, and is named under it", async () => {
      const { copied, file } = await ownList();
      edit(file, 3, /^\{[a-z0-9]+\} content · /u, (l) =>
        l.replace(/( · x [\d.]+ y [\d.]+ w [\d.]+ h [\d.]+)/u, "$1 · text 16 pt"),
      );
      const set = lastLines((await ao("save", file)).text).flatMap((l) => {
        const m = UNDER.exec(l);
        return m === null ? [] : [{ set: Number(m[1]), body: Number(m[2]) }];
      });
      expect({
        copied: copied.exit,
        named: lastLines(copied.text).filter((l) => UNDER.test(l)),
        set,
      }).toEqual({ copied: 0, named: [], set: [{ set: 16, body: 20 }] });
    });
  });
});

describe("a side somebody asked for", () => {
  const slide = (title: string, look = ""): string => `# slide · layout "Title Only"\ntitle${look}: ${title}\n`;

  /** What a save says of slide 2's title given `fact`, in a deck of four slides. */
  async function given(fact: string): Promise<string> {
    const { file } = await newDeck(...["Wash", "Rinse", "Fill", "Seal"].map((t) => slide(t)));
    const path = slidePath(file, 2);
    writeFileSync(path, readFileSync(path, "utf8").replace(/^(\{\w+\} title · .*)$/mu, `$1 · ${fact}`));
    const save = await ao("save", file);
    expect(save.exit, save.text).toBe(0);
    return save.text;
  }

  it.each([
    ["right-aligned", "words right-aligned"],
    ["centered", "words centered"],
  ])("says of a title set %s what the deck's titles are, and asks nothing", async (fact, words) => {
    const said = await given(fact);
    expect(said).toMatch(new RegExp(`\\} ${words}, where the deck's titles are left-aligned$`, "mu"));
    expect(said).not.toContain("⚑");
  });
});
