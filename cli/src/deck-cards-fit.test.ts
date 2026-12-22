// Cards that do not fit their place as asked are written as good as they can be, whole words and all, and never under
// a size a room can read.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { newDeck, partOf, slideOf } from "./testing/new-deck.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

describe("cards", () => {
  interface Card {
    readonly heading: string;
    readonly words: readonly string[];
    readonly icon?: string;
    readonly chip?: string;
    readonly stat?: string;
  }

  interface Slide {
    readonly place: "wide" | "over a takeaway" | "beside a list" | "in a low box";
    readonly arrange: string;
    readonly cards: readonly Card[];
  }

  const WORDS =
    "the tide leaves long pools behind and each warden counts what lives there before noon so that a record stands of every shore we keep from spring until frost".split(" ");

  /** `n` words from the `from`-th on, as a sentence. */
  const said = (n: number, from: number): string[] => {
    const own = Array.from({ length: n }, (_, i) => WORDS[(from * 7 + i) % WORDS.length] ?? "tide");
    return own.map((w, i) => (i === 0 ? `${w.charAt(0).toUpperCase()}${w.slice(1)}` : i === n - 1 ? `${w}.` : w));
  };

  const HEADINGS = ["North shore", "The long pier", "Mussel beds", "Granite wall", "The river mouth", "Seal rocks", "East dunes"];

  const ICONS = ["anchor", "ship", "fish", "home", "map", "eye", "sun"];

  const HEADS = {
    wide: ["Title and Content", "content: pieces"],
    "over a takeaway": ["Content and Takeaway", "content: pieces"],
    "beside a list": ["Two Content", "left: pieces"],
    "in a low box": ["Title Only", "pieces"],
  } as const;

  function textOf(s: Slide): string {
    const [layout, line] = HEADS[s.place];
    const items = s.cards.flatMap((c) => {
      const fields = [
        ...(c.icon === undefined ? [] : [`icon: ${c.icon}`]),
        ...(c.chip === undefined ? [] : [`chip: ${c.chip}`]),
        ...(c.stat === undefined ? [] : [`stat: ${c.stat}`]),
        `heading: ${c.heading}`,
        ...(c.words.length === 0 ? [] : [`text: ${c.words.join(" ")}`]),
      ];
      return fields.map((f, i) => `${i === 0 ? "- " : "  "}${f}`);
    });
    return [
      `# slide · layout "${layout}"`,
      "title: What the wardens count on every shore",
      `${line} · ${s.arrange}${s.place === "in a low box" ? " · x 0.60 y 1.80 w 12.13 h 2.60" : ""}`,
      ...items,
      ...(s.place === "over a takeaway" ? ["takeaway: Two shores lost half their mussels in a year"] : []),
      ...(s.place === "beside a list" ? ["right:", "- Counted at low tide", "- Once a month"] : []),
    ].join("\n");
  }

  const cards = (n: number, words: number, more: (i: number) => Partial<Card> = () => ({})): Card[] =>
    Array.from({ length: n }, (_, i) => ({ heading: HEADINGS[i] ?? "Shore", words: said(words, i), ...more(i) }));

  /** The slide with `n` words of its cards' texts gone, each from the text that then holds the most. */
  function cut(s: Slide, n: number): Slide {
    const kept = s.cards.map((c) => c.words.length);
    for (let i = 0; i < n; i++) {
      const most = kept.indexOf(Math.max(...kept));
      kept[most] = (kept[most] ?? 0) - 1;
    }
    return { ...s, cards: s.cards.map((c, i) => ({ ...c, words: c.words.slice(0, kept[i]) })) };
  }

  const slide = (file: string, n: number): string => readFileSync(slidePath(file, n), "utf8");

  /** The least size a slide's cards or steps set their words at, in points; Infinity for a slide with none. */
  const least = (text: string): number =>
    Math.min(
      ...text.split("\n").flatMap((l) => {
        const card = /^ {2}\{\w+\} (?:rounded rectangle|rectangle|text box) · .* · text ([\d.]+)(?:–[\d.]+)? pt/u.exec(l);
        return card === null ? [] : [Number(card[1])];
      }),
    );

  const REFUSED = /with their text at ([\d.]+) pt, the least it takes.*?expected (?:about (\d+) words? fewer|fewer pieces)/u;

  describe("cards that do not fit their place as asked", () => {
    it("are laid out another way at the size a card's words take, and the save writes them", async () => {
      const icons = cards(4, 30, (i) => ({ icon: ICONS[i] ?? "sun", stat: `${i + 2},400` }));
      const { file, saved } = await newDeck(textOf({ place: "over a takeaway", arrange: "column", cards: icons }));
      expect(saved).not.toContain("Not written");
      expect(least(slide(file, 2))).toBeGreaterThanOrEqual(14);
      expect(slide(file, 2)).not.toContain("⚑");
    });

    it("keep every word whole: steps too narrow for their longest word stand under each other, numbered in their order", async () => {
      const days = ["Wednesday", "Thursday", "Saturday", "Sunday", "Monday"].map((heading, i) => ({ heading, words: said(7, i) }));
      const { file, saved } = await newDeck(textOf({ place: "beside a list", arrange: "timeline", cards: days }));
      expect(saved).not.toMatch(/Not written|inside the word/u);
      const lines = slide(file, 2).split("\n");
      const headings = lines.flatMap((l, i) => (/\*\*(\w+day)\*\*|text box .*: (\w+day)$/u.test(l) ? [i] : []));
      expect(headings).toHaveLength(5);
      expect(least(slide(file, 2))).toBeGreaterThanOrEqual(14);
      expect(lines.flatMap((l) => / text box · .*: \*\*([1-5])\*\*$/u.exec(l)?.[1] ?? [])).toEqual(["1", "2", "3", "4", "5"]);
    });

    it("take smaller words last, and their line says how many words fewer give them their size", async () => {
      const steps: Slide = { place: "wide", arrange: "row · join arrow", cards: cards(5, 64) };
      const { file, saved } = await newDeck(textOf(steps));
      expect(saved).not.toContain("Not written");
      expect(least(slide(file, 2))).toBeGreaterThanOrEqual(12);
      const flag = /⚑ its pieces' words are ([\d.]+) pt, under the 14 pt [^:]*: cut about (\d+) words for 14 pt/u.exec(saved);
      expect(Number(flag?.[1])).toBeLessThan(14);
      const fewer = Number(flag?.[2]);
      expect(fewer).toBeLessThan(120);
      const next = await newDeck(textOf(cut(steps, fewer)));
      expect(least(slide(next.file, 2))).toBeGreaterThanOrEqual(14);
    });
  });

  /** Numbers that look random and are the same on every run. */
  function* numbers(seed: number): Generator<number, never> {
    let x = seed;
    for (;;) {
      x = (x * 1_103_515_245 + 12_345) % 2_147_483_648;
      yield Math.floor(x / 65_536);
    }
  }

  describe("slides of two to seven cards with four to fifty words each, in every place", () => {
    it("are written with every word at 12 pt or over and inside its card, or refused with the words fewer that are", { timeout: 240_000 }, async () => {
      const next = numbers(20_261);
      const one = <T>(xs: readonly T[]): T => xs[next.next().value % xs.length] as T;
      const slides = Array.from({ length: 26 }, (): Slide => {
        const [icon, chip, stat] = [one([true, false]), one([true, false, false]), one([true, false, false])];
        return {
          place: one(["wide", "over a takeaway", "beside a list", "in a low box"]),
          arrange: one(["row", "column", "grid", "grid 2", "row · join arrow", "timeline"]),
          cards: cards(one([2, 3, 4, 5, 6, 7]), one([4, 8, 14, 20, 28, 38, 50]), (i) => ({
            ...(icon ? { icon: ICONS[i] ?? "sun" } : {}),
            ...(chip ? { chip: one(["May", "Counted twice", "1,900"]) } : {}),
            ...(stat ? { stat: one(["42%", "1,900", "6 days"]) } : {}),
          })),
        };
      });
      const { file, saved } = await newDeck(...slides.map(textOf));
      const again: Slide[] = [];
      const wrong: string[] = [];
      for (const [i, s] of slides.entries()) {
        const why = REFUSED.exec(saved.split("\n").find((l) => l.startsWith(`- slides/01${String.fromCodePoint(97 + i)}.md`) && l.includes("Not written")) ?? "");
        const text = slide(file, i + 2);
        if (why !== null) {
          if (why[1] !== "12") wrong.push(`${i}: refused at ${why[1]} pt`);
          if (why[2] !== undefined) again.push(cut(s, Number(why[2])));
        } else if (!(least(text) >= 12)) wrong.push(`${i}: its words are ${least(text)} pt`);
        else if (/overflow|may not fit|covering|off the slide/u.test(text)) wrong.push(`${i}: ${text.split("\n").find((l) => /overflow|may not fit|covering|off the slide/u.test(l))}`);
      }
      expect(wrong).toEqual([]);
      expect(again.length).toBeLessThan(slides.length / 4);
      if (again.length > 0) expect((await newDeck(...again.map(textOf))).saved).not.toContain("Not written");
    });
  });
});

describe("on a slide 5.63 in high", () => {
  const OPTIONS = [
    "pieces · row · x 0.60 y 1.50 w 8.65 h 2.70",
    "  - stat: 9,600 crowns",
    "    heading: A: two late ferries",
    "    text: Runs at 20:10 and 22:15 on weekdays. Can start in May. No Saturday crossing.",
    "    icon: ship",
    "    badge: Recommended",
    "  - stat: 7,100 crowns",
    "    heading: B: a boat on call",
    "    text: Eight seats, 19:00 to 23:00, booked an hour ahead. One in three calls served.",
    "    icon: phone",
    "  - stat: 4,000 crowns",
    "    heading: C: taxi vouchers",
    "    text: The harbour pays half a taxi round the bay, for residents on a list.",
    "    icon: ticket",
  ];

  /** A new deck of this slide size with the options on a slide, saved. */
  async function saved(size: string) {
    const file = written("Late ferry.pptx", new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const deck = join(`${file}.ao`, "deck.md");
    writeFileSync(deck, readFileSync(deck, "utf8").replace(/^slide size: .*$/mu, `slide size: ${size}`));
    expect((await ao("save", file)).exit).toBe(0);
    writeFileSync(join(`${file}.ao`, "slides", "01a.md"), ['# slide · layout "Title Only"', "title: Three ways home", ...OPTIONS, ""].join("\n"));
    return { file, ...(await ao("save", file)) };
  }

  /** The sizes the slide's words are set at, in points. */
  const sizes = (xml: string): number[] => [...xml.matchAll(/ sz="(\d+)"/gu)].map((m) => Number(m[1]) / 100);

  describe("three options with a figure, a heading, a sentence and an icon each", () => {
    it("are written on a slide 5.63 in high, no text of theirs under 10.5 pt but the badge's", async () => {
      const { file, exit, text } = await saved("10.00 × 5.63 in");
      expect(text).not.toContain("the least it takes");
      expect(exit).toBe(0);
      const xml = deckPart(file, "ppt/slides/slide2.xml");
      expect(xml).toContain("booked an hour ahead");
      const words = [...xml.matchAll(/<a:r>.*?<\/a:r>/gsu)].filter((m) => !m[0].includes("RECOMMENDED") && !m[0].includes("Recommended"));
      expect(Math.min(...words.flatMap((m) => sizes(m[0])))).toBeGreaterThanOrEqual(10.5);
    });
  });
});

describe("badges", () => {
  interface Part {
    readonly top: number;
    readonly foot: number;
    readonly fill: string;
  }

  /** The cards of slide 2 and their badges, each from the top, in inches, with their fills. */
  function parts(file: string): { readonly cards: Part[]; readonly badges: Part[] } {
    const group = slideOf(file, 2).slide.pieces.flatMap((p) => p.children);
    const boxes = group
      .filter((p) => p.geometry === "roundRect")
      .map((p) => ({ top: p.box.y / 914_400, foot: (p.box.y + p.box.h) / 914_400, fill: JSON.stringify(p.fill) }))
      .sort((a, b) => a.top - b.top);
    return { cards: boxes.filter((b) => b.foot - b.top > 0.5), badges: boxes.filter((b) => b.foot - b.top <= 0.5) };
  }

  const cards = (arrange: string, tone: string): string =>
    `content: pieces · ${arrange}\n` +
    ["Mend the weir", "Clear the race"]
      .map((heading, i) => `  - badge: Job ${i + 1}\n    heading: ${heading}\n    text: Before the first frost\n    tone: ${tone}`)
      .join("\n");

  describe.each(["Closing", "Title and Content"])("on a slide of %s", (layout) => {
    it.each(["accent"])("badges stand clear of the cards above and of their own, %s ones", async (tone) => {
      const { file } = await newDeck(`# slide · layout "${layout}"\ntitle: Two jobs\n${cards("column", tone)}`);
      const { cards: made, badges } = parts(file);
      expect([made.length, badges.length]).toEqual([2, 2]);
      expect((badges[1]?.top ?? 0) - (made[0]?.foot ?? 0)).toBeGreaterThan(0.1);
      expect(badges.map((b, i) => b.fill === made[i]?.fill)).toEqual([false, false]);
    });
  });
});

describe("a sentence in a figure's place", () => {
  const slide = (content: string, takeaway: string | null): string =>
    [
      '# slide · layout "Big Number"',
      "title: Most kites never come back",
      `content: ${content}`,
      ...(takeaway === null ? [] : [`takeaway: ${takeaway}`]),
    ].join("\n");

  const overOf = (file: string): string =>
    (readFileSync(slidePath(file, 2), "utf8")
      .split("\n")
      .find((l) => l.includes("⚑ overflows")) ?? "").replace(/\{[a-z0-9]+\}/gu, "{a}").replace(/\d+\.\d\d in/gu, "N in").trim();

  describe("a sentence in the place of one figure", () => {
    it.each([
      [
        "that opens with it",
        "6.8% of the kites we lent in the spring were lost over the lake or kept. We allow for 2%.",
        "We lent about 2,300 kites.",
        "⚑ overflows by N in (needs N in): one figure stands alone here, its sentence on the takeaway's line: write `{a} 6.8%`, and write `{a} of the kites we lent in the spring were lost over the lake or kept. We allow for 2%.`, what that line says now in the notes or on a slide of its own",
      ],
    ])("%s gets the lines to write in place of a text size", async (_, content, takeaway, said) => {
      const { file } = await newDeck(slide(content, takeaway));
      expect(overOf(file)).toBe(said);
    });
  });
});

describe("a figure in a card as wide as the slide", () => {
  const slide = (title: string, content: string, layout = "Title and Content"): string =>
    `# slide · layout "${layout}"\ntitle: ${title}\n${content}`;

  describe("one figure in a card as wide as the slide", () => {
    const band = (text: string): string => `content: pieces · row
  - stat: 12
    text: ${text}
    chip: Aim 10`;
    const placeOf = (xml: string, words: string): { x: number; size: number } => {
      const sp = [...xml.matchAll(/<p:sp>.*?<\/p:sp>/gsu)].map((m) => m[0]).find((s) => s.includes(`>${words}`)) ?? "";
      const [, x] = /<a:off x="(\d+)"/u.exec(sp) ?? [];
      return { x: Number(x) / 914_400, size: Number(/ sz="(\d+)"/u.exec(sp)?.[1] ?? 0) / 100 };
    };

    it("stands large at the left, and its words beside it", async () => {
      const { file } = await newDeck(slide("Fewer cracked pots", band("cracked pots a week, where there were thirty")));
      const xml = partOf(file, "/ppt/slides/slide2.xml");
      const figure = placeOf(xml, "12");
      expect(figure.size).toBeGreaterThanOrEqual(60);
      expect(figure.x).toBeLessThan(1.2);
      const own = [...xml.matchAll(/<p:sp>.*?<\/p:sp>/gsu)].map((m) => m[0]).find((s) => s.includes(">12<")) ?? "";
      expect(own).not.toContain("cracked pots a week");
    });
  });
});
