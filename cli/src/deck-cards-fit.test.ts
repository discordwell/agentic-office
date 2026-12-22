// Cards on a new slide that do not fit their place as asked are written all the same, as good as the place lets them be:
// laid out another way, then higher where the slide has room, then with smaller words, down to 12 pt, whose line says how
// many words fewer give them their size. Only what does not fit at 12 pt is refused, with the number of words that would,
// and the least size named is the same from one save to the next. A generator lays out slides of every number of cards,
// words, icons and places; expected values are the sizes and boxes the folder reads back.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";

afterEach(removeCopies);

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
const HEADINGS = ["North shore", "The long pier", "Mussel beds", "Harbour wall", "The river mouth", "Seal rocks", "East dunes"];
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

  it("have an arrow from the middle of one circle to the next, wherever their words stand in them", async () => {
    const steps = cards(3, 12, (i) => ({ icon: ICONS[i] ?? "sun" }));
    steps[1] = { ...(steps[1] as Card), words: said(30, 1) };
    const { file } = await newDeck(textOf({ place: "wide", arrange: "row · join arrow", cards: steps }));
    const middles = (kind: RegExp): number[] =>
      slide(file, 2).split("\n").flatMap((l) => {
        const m = kind.test(l) ? / y ([\d.]+) w [\d.]+ h ([\d.]+)/u.exec(l) : null;
        return m === null ? [] : [Number(m[1]) + Number(m[2]) / 2];
      });
    const circles = middles(/ oval · /u);
    const arrows = middles(/ arrow · /u);
    expect([circles.length, arrows.length]).toEqual([3, 2]);
    for (const y of arrows) expect(Math.abs(y - (circles[0] ?? 0))).toBeLessThan(0.03);
  });

  it("take the room under a low box before their words are smaller", async () => {
    const { file, saved } = await newDeck(textOf({ place: "in a low box", arrange: "row · join arrow", cards: cards(4, 50) }));
    expect(saved).not.toContain("Not written");
    expect(least(slide(file, 2))).toBeGreaterThanOrEqual(14);
    const [, y, h] = / group "Pieces" · x [\d.]+ y ([\d.]+) w [\d.]+ h ([\d.]+)/u.exec(slide(file, 2)) ?? [];
    expect(Number(h)).toBeGreaterThan(2.6);
    expect(Number(y) + Number(h)).toBeLessThanOrEqual(6.56);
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

  it("are refused where they do not fit at 12 pt, with the number of words fewer that do", async () => {
    const much: Slide = { place: "beside a list", arrange: "column", cards: cards(5, 60) };
    const { file, saved } = await newDeck(textOf(much));
    const why = REFUSED.exec(saved);
    expect(why?.[1]).toBe("12");
    const fewer = Number(why?.[2]);
    expect(fewer).toBeGreaterThan(20);
    // The same slide beside cards of the deck's own with larger words, which moved the least size named.
    const own = ["text box", "text box"].map((kind, i) => `${kind} · x ${(1 + 5 * i).toFixed(2)} y 2.00 w 4.00 h 1.50 · fill bg2 · text 20 pt: Counted twice`);
    writeFileSync(join(`${file}.ao`, "slides/01z.md"), ['# slide · layout "Title Only"', "title: Two counts", ...own, ""].join("\n"));
    expect(REFUSED.exec((await ao("save", file)).text)?.slice(1, 3)).toEqual(["12", String(fewer)]);
    const next = await newDeck(textOf(cut(much, fewer)));
    expect(next.saved).not.toContain("Not written");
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
