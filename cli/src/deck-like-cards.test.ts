// Cards of a new deck in the look of another are that deck's own cards, with its numbers, its shape and the words
// they are given.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, type GPiece, type GSlide, writePptx } from "@agentic-office/bench/generator/pptx";
import {
  type DeckModel,
  drawColor,
  effectiveRun,
  type PieceModel,
  type SlideModel,
} from "@agentic-office/service/core/pml";
import { afterAll, beforeAll, describe, expect, test } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { BRASS, drawnDeck, LINEN, LOOM_WORDS, ROW } from "./testing/drawn-deck.ts";
import { removeCopies, written } from "./testing/files.ts";
import { savedDeck } from "./testing/foot.ts";
import { freeFile, partTexts } from "./testing/like-deck.ts";

const EMU = 914_400;

const every = (ps: readonly PieceModel[]): PieceModel[] => ps.flatMap((p) => [p, ...every(p.children)]);

const said = (p: PieceModel): string => (p.text?.paragraphs ?? []).flatMap((q) => q.runs.map((r) => ("text" in r ? r.text : ""))).join("");

describe("drawn by hand", () => {
  afterAll(removeCopies);

  const inch = (v: number): number => Math.round((v / EMU) * 100) / 100;

  /** Whether the piece draws its box in `rgb`, by the deck's own theme. */
  function filled(deck: DeckModel, p: PieceModel, rgb: string): boolean {
    const [master] = deck.masters;
    if (typeof p.fill !== "object" || master === undefined || master.clrMap === null) return false;
    return drawColor(p.fill, { theme: master.theme.colors, map: master.clrMap }).rgb === rgb;
  }

  /** How the first run of the piece that says `words` is drawn: its face, size, colour and weight. */
  function shown(deck: DeckModel, s: SlideModel, words: string): Readonly<Record<string, unknown>> | null {
    const find = (ps: readonly PieceModel[], path: readonly number[]): ReturnType<typeof shown> => {
      for (const [i, p] of ps.entries()) {
        const at = [...path, i];
        if (said(p).startsWith(words)) {
          const r = effectiveRun(deck, s, { piece: at }, 0, 0);
          return { face: r.face, sizePt: r.sizePt, rgb: r.color.rgb, bold: r.bold };
        }
        const inner = find(p.children, at);
        if (inner !== null) return inner;
      }
      return null;
    };
    return find(s.pieces, []);
  }

  async function made(): Promise<{ readonly file: string; readonly text: string }> {
    const from = written("Loom.pptx", drawnDeck());
    const file = freeFile("Hives.pptx");
    const r = await ao("new", file, "--like", from);
    expect(r).toMatchObject({ exit: 0 });
    return { file, text: r.text };
  }

  const slide = (file: string, name: string, text: string): void => writeFileSync(join(`${file}.ao`, "slides", name), text);

  const HEADS = ["Feed", "Watch", "Split", "Shade", "Store", "Label"];

  const cards = (n: number, text: string): string =>
    HEADS.slice(0, n)
      .map((h) => `  - heading: ${h}\n    text: ${text}\n`)
      .join("");

  const row = (title: string, n: number, text = "Sugar water in the first cold week."): string =>
    `# slide · layout "Title and cards"\ntitle: ${title}\ncontent: pieces\n${cards(n, text)}`;

  describe("a new deck like one whose look is drawn on its slides", () => {
    let [file, receipt] = ["", ""];
    let saved: ReturnType<typeof savedDeck>;
    beforeAll(async () => {
      ({ file } = await made());
      writeFileSync(join(`${file}.ao`, "deck.md"), readFileSync(join(`${file}.ao`, "deck.md"), "utf8").replace(/^footer:.*$/mu, "footer: Hill apiary"));
      slide(file, "01.md", '# slide · layout "Title slide"\ntitle: Nine hives by June\nsubtitle: The plan for spring\n');
      slide(file, "02.md", row("Two jobs a week", 2));
      slide(file, "03.md", row("Three jobs a week", 3));
      slide(file, "04.md", row("Five jobs a week", 5));
      slide(file, "05.md", '# slide · layout "Title and table"\ntitle: Honey by hive\ncontent: table\n  | Hive | Jars |\n  | Orchard | 31 |\n  | Hedge | 18 |\n');
      receipt = (await ao("save", file)).text;
      saved = savedDeck(file);
    }, 60_000);

    const at = (n: number): SlideModel => {
      expect(saved.deck.slides, receipt).toHaveLength(5);
      const s = saved.deck.slides[n - 1];
      if (s === undefined) throw new Error(`no slide ${n}`);
      return s;
    };
    const cardsOn = (n: number): PieceModel[] => every(at(n).pieces).filter((p) => filled(saved.deck, p, LINEN));

    test("holds none of the other's words in any part", () => {
      const parts = [...partTexts(file)];
      for (const word of LOOM_WORDS) expect(parts.filter(([, t]) => t.includes(word)).map(([n]) => n), word).toEqual([]);
    });

    test.each([
      [2, 2],
    ])("slide %i: %i cards are the other's own card, side by side over the row it had", (n, count) => {
      const boxes = cardsOn(n).map((p) => p.box).sort((a, b) => a.y - b.y || a.x - b.x);
      expect(boxes).toHaveLength(count);
      expect(every(at(n).pieces).filter((p) => filled(saved.deck, p, BRASS))).toHaveLength(count);
      expect([inch(boxes[0]?.x ?? 0), inch(boxes[0]?.y ?? 0)]).toEqual([ROW.left, ROW.y]);
      for (const b of boxes) expect(inch(b.x + b.w)).toBeLessThanOrEqual(ROW.right);
      for (const [i, b] of boxes.entries()) for (const c of boxes.slice(i + 1)) expect(b.x + b.w <= c.x || b.y + b.h <= c.y).toBe(true);
      for (const h of HEADS.slice(0, count)) expect(shown(saved.deck, at(n), h)).toMatchObject({ face: "Arial", rgb: BRASS, bold: true });
    });

    test("pale words the other deck's cards have are its look, and pale words of another colour are named", async () => {
      expect(receipt).toContain("slides/03");
      expect(receipt).not.toContain("hard to read");
      slide(file, "06.md", `${row("Two more jobs", 2)}text box · x 0.70 y 5.40 w 6.00 h 0.40 · words 9AAE8A on FFFFFF: Bring your own veil\n`);
      expect((await ao("save", file)).text).toMatch(/slides\/06[^\n]* text box: ⚑ these words are hard to read/u);
    });

    test("cards whose words no size of theirs holds are said not to fit", async () => {
      slide(file, "07.md", row("Everything at once", 6, "Feed them, watch the entrance, clear the grass and weigh each hive on the first dry day. ".repeat(5).trim()));
      const r = await ao("save", file);
      expect(r.text).toMatch(/^- slides\/07\.md line 3: [^\n]*Not written: the pieces need/mu);
    });
  });
});

describe("circles", () => {
  afterAll(removeCopies);

  const words = (text: string, y: number, size: number): GPiece => ({ kind: "shape", name: "Head", textBox: true, box: box(0.7, y, 10, 0.8), body: { paras: [{ runs: [{ text, size, bold: true, color: { rgb: "2B5EA7" } }] }] } });

  const circle = (x: number, text: string, rgb: string): GPiece => ({
    kind: "shape",
    name: "Ring",
    geom: "ellipse",
    box: box(x, 2, 2.7, 2.7),
    fill: { rgb },
    body: { anchor: "ctr", paras: [{ align: "ctr", runs: [{ text, size: 40, bold: true, color: { rgb: "FFFFFF" } }] }] },
  });

  const slide = (...pieces: readonly GPiece[]): GSlide => ({ layout: "Blank", pieces });

  const rings = (): Uint8Array =>
    writePptx({
      title: "Rings",
      theme: {
        name: "Office",
        colors: {
          ...{ dk1: "000000", lt1: "FFFFFF", dk2: "44546A", lt2: "E7E6E6", accent1: "4472C4", accent2: "ED7D31" },
          ...{ accent3: "A5A5A5", accent4: "FFC000", accent5: "5B9BD5", accent6: "70AD47", hlink: "0563C1", folHlink: "954F72" },
        },
        major: "Calibri",
        minor: "Calibri",
      },
      sectionTitleSize: 40,
      charts: [],
      media: [],
      slides: [slide(words("Cutting up a whole", 2.4, 44)), slide(words("Which is more?", 0.4, 28), circle(0.7, "1/2", "2E8B57"), circle(4.2, "1/3", "C8502D"), circle(7.7, "1/4", "7D5BA6"))],
    });

  test("a circle that holds a line in place of a figure stays round, its words standing in it", async () => {
    const file = freeFile("Tides.pptx");
    expect(await ao("new", file, "--like", written("Rings.pptx", rings()))).toMatchObject({ exit: 0 });
    const heads = ["The sea comes in twice a day and goes out again twice", "The moon pulls the water up the beach as it passes over", "A boat in port waits for the water before it can leave"];
    writeFileSync(join(`${file}.ao`, "slides", "01.md"), `# slide · layout "Title and figures"\ntitle: Why the sea moves\ncontent: pieces\n${heads.map((h) => `  - heading: ${h}\n`).join("")}`);
    const receipt = await ao("save", file);
    const { deck } = savedDeck(file);
    const [made] = deck.slides;
    const at = (made?.pieces ?? []).flatMap((p, i) => (p.geometry === "ellipse" ? [{ p, path: [i] }] : p.children.flatMap((q, k) => (q.geometry === "ellipse" ? [{ p: q, path: [i, k] }] : []))));
    expect(at.map(({ p }) => said(p))).toEqual(heads);
    for (const { p, path } of at) {
      expect(Math.abs(p.box.w - p.box.h)).toBeLessThan(9_144);
      if (made !== undefined) expect(effectiveRun(deck, made, { piece: path }, 0, 0).sizePt).toBeGreaterThanOrEqual(14);
    }
    expect(receipt.text).not.toMatch(/its words fill|overflow/u);
  });
});

describe("with a number each", () => {
  afterAll(removeCopies);

  const lines = (p: PieceModel): string[] => (p.text?.paragraphs ?? []).map((q) => q.runs.map((r) => ("text" in r ? r.text : "")).join(""));

  const HEADS = ["Feed", "Watch", "Split"];

  const row = (title: string, key: string, counts: readonly string[]): string =>
    `# slide · layout "Title and cards"\ntitle: ${title}\ncontent: pieces\n${counts.map((c, i) => `  - ${key}: ${c}\n    heading: ${HEADS[i]}\n    text: Sugar water in May.\n`).join("")}`;

  type Deck = ReturnType<typeof savedDeck>;

  /** The words of slide `i`'s own pieces, its number aside. */
  const words = (deck: Deck, i: number): string[] => every(deck.deck.slides[i]?.pieces ?? []).filter((p) => p.placeholder === null).flatMap(lines).filter((t) => t !== "");

  async function made(from: Uint8Array, slides: readonly string[]): Promise<Deck> {
    const file = freeFile("Hives.pptx");
    expect(await ao("new", file, "--like", written("Loom.pptx", from))).toMatchObject({ exit: 0 });
    slides.forEach((text, i) => writeFileSync(join(`${file}.ao`, "slides", `0${i + 1}.md`), text));
    expect(await ao("save", file)).toMatchObject({ exit: 0 });
    return savedDeck(file);
  }

  describe("a number typed on each of the deck's own cards, which number themselves", () => {
    let deck: Deck;
    beforeAll(async () => {
      const slides = [row("Labels as it counts", "label", ["I", "II", "III"]), row("Labels in figures", "label", ["1", "2", "3"]), row("Figures", "stat", ["01", "02", "03"]), row("Labels that say more", "label", ["1 May", "2 June", "3 July"])];
      deck = await made(drawnDeck({ numbered: true }), slides);
    }, 60_000);

    const counts = (i: number): string[] => words(deck, i).filter((t) => /^[IVX\d]+$/u.test(t)).sort();

    test.each([
      [1, "labels in the deck's own numerals"],
    ])("slide %i, %s: each card shows its number once, as the deck counts", (n) => {
      expect(counts(n - 1)).toEqual(["I", "II", "III"]);
    });
  });

  test("a number typed on each card of a deck whose cards show none leads the card's heading", async () => {
    const deck = await made(drawnDeck(), [row("Three jobs", "label", ["1", "2", "3"])]);
    expect(words(deck, 0).filter((t) => t !== "Sugar water in May.")).toEqual(["1. Feed", "2. Watch", "3. Split"]);
  });
});

describe("with a badge", () => {
  afterAll(removeCopies);

  const card = (head: string, more = ""): string => `  - heading: ${head}\n    text: Sugar water in the first cold week.\n${more}`;

  const row = (title: string, cards: string): string => `# slide · layout "Title and cards"\ntitle: ${title}\ncontent: pieces\n${cards}`;

  describe("a badge or a tone on one of the deck's own cards", () => {
    let deck: ReturnType<typeof savedDeck>;
    beforeAll(async () => {
      const file = freeFile("Hives.pptx");
      expect(await ao("new", file, "--like", written("Loom.pptx", drawnDeck()))).toMatchObject({ exit: 0 });
      const slide = (name: string, text: string): void => writeFileSync(join(`${file}.ao`, "slides", name), text);
      slide("01.md", row("A badge", card("Feed") + card("Watch", "    badge: By 1 May\n    tone: accent\n") + card("Split")));
      slide("02.md", row("A tone alone", card("Feed", "    tone: dark\n") + card("Watch")));
      slide("03.md", row("One tone on all", card("Feed", "    tone: accent\n") + card("Watch", "    tone: accent\n")));
      slide("04.md", row("A long badge", card("Feed", "    badge: Only where the first cold week comes before the end of October\n") + card("Watch")));
      expect(await ao("save", file)).toMatchObject({ exit: 0 });
      deck = savedDeck(file);
    }, 60_000);

    const colour = (p: PieceModel): string | null => {
      const [m] = deck.deck.masters;
      return typeof p.fill !== "object" || m === undefined || m.clrMap === null ? null : drawColor(p.fill, { theme: m.theme.colors, map: m.clrMap }).rgb;
    };
    /** The boxes of the slide's cards in the other deck's colour, from the left. */
    const boxes = (i: number): PieceModel[] => every(deck.deck.slides[i]?.pieces ?? []).filter((p) => colour(p) === LINEN && p.box.h > EMU);

    test("the cards are the deck's own, and the badge stands on the middle of its card's top edge", () => {
      const own = boxes(0);
      expect(own.map((p) => [Math.round((p.box.w / EMU) * 10) / 10, Math.round((p.box.h / EMU) * 10) / 10])).toEqual([[3.8, 3], [3.8, 3], [3.8, 3]]);
      const badge = every(deck.deck.slides[0]?.pieces ?? []).find((p) => said(p) === "By 1 May");
      const second = own[1]?.box;
      expect(badge).toBeDefined();
      if (badge === undefined || second === undefined) return;
      expect(Math.abs(badge.box.x + badge.box.w / 2 - (second.x + second.w / 2))).toBeLessThan(0.01 * EMU);
      expect(Math.abs(badge.box.y + badge.box.h / 2 - ROW.y * EMU)).toBeLessThan(0.02 * EMU);
      const pill = every(deck.deck.slides[0]?.pieces ?? []).find((p) => p !== badge && p.geometry === "roundRect" && p.box.x === badge.box.x);
      expect(pill === undefined ? null : colour(pill)).not.toBeNull();
      expect(pill === undefined ? null : colour(pill)).not.toBe(LINEN);
    });
  });
});

describe("one of two dimmed", () => {
  afterAll(removeCopies);

  const [INK, DIM, RUST, PALE] = ["26323A", "B4BBBF", "B5462F", "E3DED6"];

  const text = (name: string, x: number, y: number, w: number, lines: readonly string[], size: number, rgb: string): GPiece => ({
    kind: "shape",
    name,
    textBox: true,
    box: box(x, y, w, lines.length > 1 ? 2.4 : 0.6),
    body: { paras: lines.map((t) => ({ runs: [{ text: t, size, color: { rgb } }], ...(lines.length > 1 ? { bullet: { char: "•" } } : {}) })) },
  });

  const WAYS = [
    { mark: "A", head: "Barge again", lines: ["Carries forty crates", "Stops when the lock is shut"] },
    { mark: "B", head: "Carts by road", lines: ["Leave at any hour", "Two drivers a day"] },
  ] as const;

  /** One of the two ways at its side of the slide, lit or dimmed. */
  const way = (k: 0 | 1, lit: boolean): GPiece[] => {
    const [x, { mark, head, lines }] = [0.8 + 6.2 * k, WAYS[k]];
    const ink = lit ? INK : DIM;
    return [
      { kind: "shape", name: "Mark", geom: "ellipse", box: box(x, 1.9, 0.55, 0.55), fill: { rgb: lit ? RUST : PALE }, body: { anchor: "ctr", paras: [{ align: "ctr", runs: [{ text: mark, size: 18, bold: true, color: { rgb: lit ? "FFFFFF" : DIM } }] }] } },
      text("Way", x + 0.75, 1.88, 4.7, [head], 24, ink),
      text("Said", x, 2.8, 5.5, lines, 20, ink),
    ];
  };

  const page = (title: string, ...pieces: readonly GPiece[]): GSlide => ({ layout: "Blank", pieces: [text("Head", 0.8, 0.5, 11.7, [title], 30, INK), ...pieces] });

  const weighed = (): Uint8Array =>
    writePptx({
      title: "Crates",
      theme: {
        name: "Office",
        colors: {
          ...{ dk1: "000000", lt1: "FFFFFF", dk2: "44546A", lt2: "E7E6E6", accent1: "4472C4", accent2: "ED7D31" },
          ...{ accent3: "A5A5A5", accent4: "FFC000", accent5: "5B9BD5", accent6: "70AD47", hlink: "0563C1", folHlink: "954F72" },
        },
        major: "Calibri",
        minor: "Calibri",
      },
      sectionTitleSize: 40,
      charts: [],
      media: [],
      slides: [
        { layout: "Blank", pieces: [text("Head", 0.9, 2.6, 11, ["Barge or cart for the crates"], 46, INK)] },
        page("The barge is what we know", ...way(0, true), ...way(1, false)),
        page("Carts go when we like", ...way(0, false), ...way(1, true)),
        page("The yard asks for carts", ...way(0, false), ...way(1, true)),
      ],
    });

  const every = (ps: readonly PieceModel[], path: readonly number[] = []): { readonly p: PieceModel; readonly path: readonly number[] }[] =>
    ps.flatMap((p, i) => [{ p, path: [...path, i] }, ...every(p.children, [...path, i])]);

  describe("a new deck like one that dims the way it does not speak of", () => {
    let file = "";
    let saved: ReturnType<typeof savedDeck>;
    const panels = (tones: readonly string[]): string =>
      `content: pieces\n${["Green", "Yard"].map((h, i) => `  - heading: ${h}\n    text: Room for forty stalls\n${tones[i] === "" ? "" : `    tone: ${tones[i] ?? ""}\n`}`).join("")}`;
    beforeAll(async () => {
      file = freeFile("Market.pptx");
      const made = await ao("new", file, "--like", written("Crates.pptx", weighed()));
      expect(made).toMatchObject({ exit: 0 });
      [["", ""], ["", "accent"], ["accent", ""]].forEach((tones, i) => writeFileSync(join(`${file}.ao`, "slides", `0${i + 1}.md`), `# slide · layout "Title and two panels"\ntitle: Where the market goes\n${panels(tones)}`));
      expect(await ao("save", file)).toMatchObject({ exit: 0 });
      saved = savedDeck(file);
    }, 60_000);

    /** The colour each heading is drawn in on slide `i`. */
    const inks = (i: number): string[] => {
      const slide = saved.deck.slides[i];
      return slide === undefined ? [] : ["Green", "Yard"].map((h) => {
        const at = every(slide.pieces).find(({ p }) => said(p) === h);
        return at === undefined ? "" : effectiveRun(saved.deck, slide, { piece: at.path }, 0, 0).color.rgb;
      });
    };

    test("lights every panel with no tone, and dims the others beside the one with it", () => {
      expect([0, 1, 2].map(inks)).toEqual([[INK, INK], [DIM, INK], [INK, DIM]]);
    });
  });
});
