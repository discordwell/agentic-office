// A slide a save made or left with an empty part is told once what would fill it, and one that is full, or was so
// before, is left alone.
import { copyFileSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { basename, dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { ao, edit, openedAsMade, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck, levelRuleOn, outlinedCardsOn, partsRewritten } from "./testing/decks.ts";
import { type Faced, facedPages } from "./testing/faced-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";
import { bandPng, framedSquarePng } from "./testing/png.ts";

describe("an empty band", () => {
  afterEach(removeCopies);

  const HEAD = /^Slides this save added or rearranged that stand empty\b/u;

  /** The receipt's band lines by slide file: what each says. */
  function bands(text: string): Map<string, string> {
    const lines = text.split("\n");
    const at = lines.findIndex((l) => HEAD.test(l));
    const out = new Map<string, string>();
    if (at < 0) return out;
    for (const l of lines.slice(at + 1)) {
      const m = /^- (slides\/\S+\.md): (.*)$/u.exec(l);
      if (m === null) break;
      out.set(m[1] ?? "", m[2] ?? "");
    }
    return out;
  }

  const fileOf = (deck: string, n: number): string => `slides/${basename(slidePath(deck, n))}`;

  interface InchBox {
    readonly y: number;
    readonly h: number;
  }

  /** The box of the first line of slide n that `find` matches. */
  function boxOn(deck: string, n: number, find: RegExp): InchBox {
    const line = readFileSync(slidePath(deck, n), "utf8")
      .split("\n")
      .find((l) => find.test(l));
    const m = / · x [\d.]+ y ([\d.]+) w [\d.]+ h ([\d.]+)/u.exec(line ?? "");
    if (m === null) throw new Error(`no box on slide ${n} for ${String(find)}`);
    return { y: Number(m[1]), h: Number(m[2]) };
  }

  const f2 = (v: number): string => v.toFixed(2);

  const picture = (box: string, name: string): string =>
    `picture · ${box}: ${name}\n  alt: A dark band`;

  /** A new deck from the starter, the slides written after its cover, saved: the deck and the save's receipt. */
  async function newDeck(slides: readonly string[]): Promise<{ file: string; text: string }> {
    const file = written("New.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const dir = dirname(file);
    // Each image's shape is its box's: 4 by 1, 5 by 1, and 16 by 9.
    writeFileSync(join(dir, "wide.png"), bandPng(400, 100, 0, 0));
    writeFileSync(join(dir, "wider.png"), bandPng(500, 100, 0, 0));
    writeFileSync(join(dir, "screen.png"), bandPng(160, 90, 0, 0));
    slides.forEach((s, i) =>
      writeFileSync(join(`${file}.ao`, `slides/01${"abcdef"[i] ?? "z"}.md`), s),
    );
    const saved = await ao("save", file);
    return { file, text: saved.text };
  }

  const CHART = [
    "content: chart column",
    "  title: Savings against cost",
    "  categories: Year 1 · Year 2",
    '  series "Savings": 10 · 20',
  ].join("\n");

  const SLIDES = [
    // 2: the content placeholder filled whole by a chart.
    `# slide · layout "Title and Content"\ntitle: A full slide\n${CHART}\n`,
    // 3: a picture across the top inch of the content area.
    `# slide · layout "Title and Content"\ntitle: A band below\n${picture("x 0.60 y 1.85 w 4.00 h 1.00", "wide.png")}\n`,
    // 4: a picture at the top and one at the foot of the content area.
    `# slide · layout "Title and Content"\ntitle: A band between\n${picture("x 0.60 y 1.85 w 4.00 h 0.80", "wider.png")}\n${picture("x 0.60 y 5.75 w 4.00 h 0.80", "wider.png")}\n`,
    // 5: a title and nothing under it.
    '# slide · layout "Title Only"\ntitle: Nothing under the title\n',
    // 6: a picture over the whole slide.
    `# slide · layout "Title Only"\ntitle: Over a photo\n${picture("x 0.00 y 0.00 w 13.33 h 7.50", "screen.png")}\n`,
    // 7: a cover.
    '# slide · layout "Title Slide"\ntitle: A second cover\n',
  ];

  describe("a save's receipt of the slides it added", () => {
    it("names each band of a content area with no ink, a third of its height or more, with its size", async () => {
      const { file, text } = await newDeck(SLIDES);
      const named = bands(text);
      // The chart takes the content placeholder's place: the content area.
      const area = boxOn(file, 2, /\bchart\b/u);
      const foot = area.y + area.h;
      const title5 = boxOn(file, 5, /^\{[a-z0-9]+\} title\b/u);
      expect({
        below: named.get(fileOf(file, 3)),
        between: named.get(fileOf(file, 4)),
        empty: named.get(fileOf(file, 5))?.split(" to ")[0],
      }).toEqual({
        below: `${f2(foot - 2.85)} in with no ink below its pieces (y 2.85 to ${f2(foot)} in), of its content area's ${f2(area.h)} in height`,
        between: `3.10 in with no ink between its pieces (y 2.65 to 5.75 in), of its content area's ${f2(area.h)} in height`,
        empty: `no ink in its content area (y ${f2(title5.y + title5.h)}`,
      });
    });
  });

  const titleOnly = (title: string): string => `# slide · layout "Title Only"\ntitle: ${title}\n`;

  describe("a save's receipt of pieces another tool drew", () => {
    it("counts a shape's outline and a level line as ink, each by its own box", async () => {
      const { file } = await newDeck([
        titleOnly("Cards in their own outline"),
        titleOnly("Cards in their style's outline"),
        titleOnly("A rule"),
      ]);
      const cards = outlinedCardsOn(
        outlinedCardsOn(new Uint8Array(readFileSync(file)), 2, true),
        3,
        false,
      );
      const drawn = written("Drawn.pptx", levelRuleOn(cards, 4));
      await ao("open", drawn);
      const [group, rule] = [/^\{[a-z0-9]+\} group "Cards" · x/u, /^\{[a-z0-9]+\} line · x/u];
      // Each slide copied to the deck's end, so the save makes a slide with its pieces.
      for (const [n, to] of [
        [2, "05a.md"],
        [3, "05b.md"],
        [4, "05c.md"],
      ] as const)
        copyFileSync(slidePath(drawn, n), join(`${drawn}.ao`, "slides", to));
      const named = bands((await ao("save", drawn)).text);
      const bottom = (n: number, find: RegExp): string => {
        const b = boxOn(drawn, n, find);
        return f2(b.y + b.h);
      };
      const below = (n: number): string[] | undefined =>
        /^[\d.]+ in with no ink (\w+) its pieces \(y ([\d.]+) to /u
          .exec(named.get(fileOf(drawn, n)) ?? "")
          ?.slice(1);
      expect({ own: below(5), style: below(6), rule: below(7) }).toEqual({
        own: ["below", bottom(2, group)],
        style: ["below", bottom(3, group)],
        rule: ["below", bottom(4, rule)],
      });
    });
  });
});

describe("a new list in a deck whose own lists are as short", () => {
  afterEach(removeCopies);

  it("is not asked to fill its slide, and one in a deck with a single such list is", async () => {
    const list = (title: string, ...lines: readonly string[]): string => `# slide · layout "Title and Content"\ntitle: ${title}\ncontent:\n${lines.map((l) => `  • ${l}\n`).join("")}`;
    const said = async (own: readonly string[]): Promise<boolean> => {
      const { file } = await newDeck(...own);
      const theirs = written("Orchard.pptx", readFileSync(file));
      expect((await ao("open", theirs)).exit).toBe(0);
      writeFileSync(join(`${theirs}.ao`, "slides", "09a.md"), list("What we pick", "Quinces in the south field", "Medlars by the wall"));
      const { exit, text } = await ao("save", theirs);
      expect(exit).toBe(0);
      return text.includes("stand empty for a third");
    };
    const [first, second] = [list("What we plant", "Quinces in the south field", "Medlars by the wall"), list("What we sell", "Jars at the gate", "Crates to the town")];
    expect(await said([first, second])).toBe(false);
    expect(await said([first])).toBe(true);
  });
});

describe("a slide left emptier", () => {
  afterEach(removeCopies);

  const BOX = "text box · x 1.00 y 2.00 w 6.00 h 1.60: Planted in the south field↵Pruned in the first week of March↵Picked by the end of October";

  const UNDER = "text box · x 1.00 y 4.20 w 6.00 h 0.50: Sold at the gate";

  /** A deck opened as another program left it, whose second slide holds two boxes of words over an empty lower half. */
  async function standing(): Promise<string> {
    const { file } = await newDeck(`# slide · layout "Title Only"\ntitle: Quince trees\n${BOX}\n${UNDER}`);
    const old = written("Orchard.pptx", readFileSync(file));
    expect((await ao("open", old)).exit).toBe(0);
    return old;
  }

  const EMPTY = /no ink (?:above|below|between|in its content area)|content ends|of the slide is empty/u;

  const said = (file: string, receipt: string): boolean =>
    receipt.split("\n").some((l) => l.includes(basename(slidePath(file, 2))) && EMPTY.test(l));

  const EDITS = [
    ["moved a little down", (l: string) => l.replace(" y 2.00 ", " y 2.10 "), false],
  ] as const;

  describe("a standing slide with boxes over an empty lower half", () => {
    it.each(EDITS)("%s: is named as empty where the save left it emptier, or empty elsewhere", async (_, to, named) => {
      const file = await standing();
      edit(file, 2, /^\{[a-z0-9]+\} text box\b/u, to);
      const s = await ao("save", file);
      expect(s.text).toContain("1 change written");
      expect(said(file, s.text), s.text).toBe(named);
    });
  });
});

describe("a badge in the corner", () => {
  afterEach(removeCopies);

  /** A new deck whose layout `places` takes the slide's lines, with a picture at `box`. */
  async function deck(name: string, places: string, lines: string, box: string): Promise<string> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(dirname(file), "badge.png"), framedSquarePng(60, 10, 50));
    const layout =
      new RegExp(`^- "([^"]+)": ${places} · `, "mu").exec(readFileSync(join(`${file}.ao`, "theme.md"), "utf8"))?.[1] ??
      "";
    writeFileSync(
      join(`${file}.ao`, "slides", "02.md"),
      `# slide · layout "${layout}"\n${lines}picture · ${box}: badge.png\n  alt: Wherry board badge\n`,
    );
    expect((await ao("save", file)).exit).toBeLessThanOrEqual(1);
    return readFileSync(slidePath(file, 2), "utf8");
  }

  it("names no empty side of the content area for a badge in the slide's corner", async () => {
    const slide = await deck(
      "Cobbold crossings.pptx",
      "title, content",
      "title: Cobbold crossings\ncontent:\n  • Twelve sailings a day from Ossory pier\n",
      "x 12.00 y 0.30 w 0.80 h 0.80",
    );
    expect(slide).toMatch(/^\{[a-z0-9]+\} picture .*· x 12\.00 y 0\.30 w 0\.80 h 0\.80/mu);
    expect(slide).not.toMatch(/of the content area empty on its/u);
  });
});

describe("an empty lower part that stood so", () => {
  afterEach(() => {
    removeCopies();
    removeCanned();
  });

  const LINES = ["Ropes coiled on the quay", "Lamps filled by the porter", "Ladders oiled twice", "Bells rung at noon"];

  const TITLE = "The quay in spring";

  const SLIDE = ['# slide · layout "Title and Content"', `title: ${TITLE}`, "content:", ...LINES.map((l) => `  • ${l}`)];

  /** A deck another program left, whose second slide ends half way down, saved after `to` left it these words. */
  async function savedAfter(shown: readonly string[], to: (text: string) => string): Promise<string> {
    const { file } = await newDeck(SLIDE.join("\n"));
    const old = written("Quay.pptx", readFileSync(file));
    expect((await ao("open", old)).exit).toBe(0);
    const path = slidePath(old, 2);
    writeFileSync(path, to(readFileSync(path, "utf8")));
    const drawn = shown.map((l): Faced => ["Carlito", l]);
    const { env } = cannedSoffice([facedPages([[["Carlito", "Untitled"]], drawn])]);
    const s = await runAo(["save", old], env);
    expect(s.exit, s.text).toBe(0);
    expect(s.text).toContain("The slides this save changed, as a viewer draws them");
    return s.text;
  }

  /** The receipt's lines that name the empty part: the drawing's note, or a ⚑, which stands in its place. */
  const named = (text: string): string[] => text.split("\n").filter((l) => /lower \d+% (?:of the slide )?is empty/u.test(l));

  describe("a standing slide whose lower half is empty", () => {
    it.each([
      ["its title is reworded", TITLE, "The quay in autumn"],
    ])("has no note on it when %s", async (_, from, to) => {
      const shown = [TITLE, ...LINES].map((l) => (l === from ? to : l));
      expect(named(await savedAfter(shown, (t) => t.replace(from, to)))).toEqual([]);
    });
  });
});

describe("a box of few words", () => {
  afterEach(removeCopies);

  const EMU = 914400;

  interface Tile {
    readonly x: number;
    readonly y: number;
    readonly h: number;
    /** Its paragraphs; an empty one is an empty run. */
    readonly paras: readonly string[];
    readonly anchor: "t" | "ctr";
    /** 2.50 when absent. */
    readonly w?: number;
  }

  /** Slide 1 with filled rounded boxes 2.50 in wide, their words 18 pt bold and centred across. */
  const tilesOn = (bytes: Uint8Array, tiles: readonly Tile[]): Uint8Array =>
    partsRewritten(
      bytes,
      (d) => [d.slides[0]?.part].filter((p) => p !== undefined),
      (xml) =>
        xml.replace(
          "</p:spTree>",
          `${tiles
            .map(
              (t, i) =>
                `<p:sp><p:nvSpPr><p:cNvPr id="${960 + i}" name="tile ${960 + i}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${t.x * EMU}" y="${t.y * EMU}"/><a:ext cx="${(t.w ?? 2.5) * EMU}" cy="${t.h * EMU}"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="1F6E8C"/></a:solidFill></p:spPr><p:txBody><a:bodyPr anchor="${t.anchor}"/><a:lstStyle/>${t.paras
                  .map(
                    (w) =>
                      `<a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1800" b="1"/><a:t>${w}</a:t></a:r></a:p>`,
                  )
                  .join("")}</p:txBody></p:sp>`,
            )
            .join("")}</p:spTree>`,
        ),
    );

  /** The words-fill flags slide 1's file shows when the deck is opened. */
  async function flagged(name: string, tiles: readonly Tile[]): Promise<string[]> {
    const file = written(name, tilesOn(generatedDeck("briefing.6"), tiles));
    expect((await openedAsMade(file)).exit).toBe(0);
    return readFileSync(slidePath(file, 1), "utf8")
      .split("\n")
      .filter((l) => l.includes("⚑ its words fill"))
      .map((l) => /fill \d+% of the box(?:, and \d+ more box(?:es)?)?/u.exec(l)?.[0] ?? l);
  }

  const row = (h: number, anchor: Tile["anchor"], words: readonly (readonly string[])[]): Tile[] =>
    words.map((paras, i) => ({ x: 0.4 + 3.2 * i, y: 4.4, h, paras, anchor }));

  it("leaves the heads of a process map's lanes unflagged, however high the lanes are", async () => {
    const lane = (y: number, head: string): Tile[] => [
      { x: 0.4, y, h: 2.4, w: 12, paras: [""], anchor: "ctr" },
      { x: 0.4, y, h: 2.4, paras: [head], anchor: "ctr" },
    ];
    expect(await flagged("lanes.pptx", [...lane(1.9, "intake"), ...lane(4.4, "doorstep drop")])).toEqual([]);
  });

  it("still flags a one-line label lost in a tall box, and words at the top of a box they half fill", async () => {
    const lost = await flagged("tall panels.pptx", row(2.4, "ctr", [["intake"], ["doorstep drop"]]));
    expect(lost).toHaveLength(1);
    expect(lost[0]).toMatch(/^fill 1[0-6]% of the box, and 1 more box$/u);
    const top = await flagged("top panels.pptx", row(1.2, "t", [["intake"], ["doorstep drop"]]));
    expect(top).toHaveLength(1);
    expect(top[0]).toMatch(/^fill \d+% of the box, and 1 more box$/u);
  });
});
