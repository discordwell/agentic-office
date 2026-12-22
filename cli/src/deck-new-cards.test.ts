// New pieces on a slide: each draws its words in the order its lines give them (a card's label, heading, stat and text
// lines; a timeline step's words under its date), and a row of cards is as tall as its fullest card's words and
// padding, the space left one band under it that the save's receipt names. Expected values are the lines as written,
// the fit's own band, and the cards' boxes as the folder reads them back.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { basename, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { fitShare } from "@agentic-office/service/core/fit";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

interface Read {
  readonly line: string;
  readonly paragraphs: string[];
}

/** Slide n's pieces as the folder reads them back: each piece's line and its paragraphs, their marks taken off. */
function piecesOn(file: string, n: number): Read[] {
  const out: { line: string; paragraphs: string[] }[] = [];
  let depth = -1;
  for (const l of readFileSync(slidePath(file, n), "utf8").split("\n")) {
    const indent = l.length - l.trimStart().length;
    const m = /^\{[a-z0-9]+\} (.*)$/u.exec(l.trim());
    if (m !== null && / · x [\d.]+ y /u.test(l)) {
      out.push({ line: l, paragraphs: [] });
      depth = indent;
    } else if (m !== null && indent === depth + 2)
      out.at(-1)?.paragraphs.push((m[1] ?? "").replace(/\*/gu, ""));
  }
  return out;
}

/** A new deck from the starter with `slides` after its cover, saved: the deck and the save's receipt. */
async function newDeck(slides: readonly string[]): Promise<{ file: string; text: string }> {
  const file = written("New.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  slides.forEach((s, i) => writeFileSync(join(`${file}.ao`, `slides/01${"abc"[i] ?? "z"}.md`), s));
  const saved = await ao("save", file);
  if (saved.exit !== 0) throw new Error(saved.text);
  return { file, text: saved.text };
}

const CARDS = [
  ["stat: 6.8%", "label: of checks missing or late", "text: Internal audit, Q4"],
  ["label: Volunteers who return", "stat: 71%", "text: Up from 64% in 2025"],
  ["text: Before the figure", "stat: 42", "text: After the figure"],
];
const words = (lines: readonly string[]): string[] => lines.map((l) => l.replace(/^\w+: /u, ""));

describe("a new card", () => {
  it("draws its words in the order its lines give them", async () => {
    const items = CARDS.map((c) => `- ${c.join("\n  ")}`).join("\n");
    const { file } = await newDeck([
      `# slide · layout "Title and Content"\ntitle: Three figures\ncontent: pieces · row\n${items}\n`,
    ]);
    const drawn = piecesOn(file, 2).map((p) => p.paragraphs);
    expect(CARDS.map((c) => drawn.find((p) => p.includes(words(c)[1] ?? "")))).toEqual(
      CARDS.map(words),
    );
  });
});

describe("a new timeline", () => {
  it("draws each step's date first, then every other word in the order written", async () => {
    const { file } = await newDeck([
      [
        '# slide · layout "Title Only"',
        "title: The plan",
        "pieces · timeline",
        "  - label: Phase 1",
        "    heading: March 2027",
        "    text: Pilot at one plant",
        "  - heading: June 2027",
        "    text: Both plants",
        "",
      ].join("\n"),
    ]);
    const drawn = piecesOn(file, 2).map((p) => p.paragraphs);
    expect([
      drawn.find((p) => p.includes("March 2027")),
      drawn.find((p) => p.includes("June 2027")),
    ]).toEqual([
      ["March 2027", "Phase 1", "Pilot at one plant"],
      ["June 2027", "Both plants"],
    ]);
  });
});

const BOX = / · x [\d.]+ y ([\d.]+) w [\d.]+ h ([\d.]+) · fits(?:, ([\d.]+) in free)?/u;

describe("a new row of cards in a tall content area", () => {
  it("is half an inch taller than its fullest card's words and padding, and near the middle of the area", async () => {
    const items = [
      ["Plants", "2"],
      ["Supermarket chains", "3"],
      ["People in production", "410"],
    ].map(([label, stat]) => `- label: ${label}\n  stat: ${stat}`);
    const { file, text } = await newDeck([
      `# slide · layout "Title and Content"\ntitle: Where we are\ncontent: pieces · row\n${items.join("\n")}\n`,
    ]);
    const pieces = piecesOn(file, 2);
    const cards = pieces
      .filter((p) => p.paragraphs.length === 2)
      .map((p) => BOX.exec(p.line)?.slice(1).map(Number) ?? []);
    const group = / group "[^"]*" · x [\d.]+ y ([\d.]+) w [\d.]+ h ([\d.]+)/u.exec(
      pieces.find((p) => / group /u.test(p.line))?.line ?? "",
    );
    const [over, under] = [Number(group?.[1]) - 1.65, 6.55 - Number(group?.[1]) - Number(group?.[2])];
    const h = cards[0]?.[1] ?? 0;
    // A box's words fit when they need no more than its height less the fit's band; the fullest card's clear that band
    // by the band again. The folder rounds to 0.01 in.
    const share = fitShare("measured");
    const [least, most] = [h * (1 - share) - 0.01, h * (1 - share * share) + 0.01];
    expect({
      cards: cards.length,
      oneHeight: new Set(cards.map((c) => c[1])).size,
      // The fullest card's free space is the least.
      fullestFree: [Math.min(...cards.map((c) => c[2] ?? Number.NaN))].every(
        (free) => free >= least && free <= most,
      ),
      // Of the content area's room left, from y 1.65 to 6.55 in, a little less is over the cards than under them.
      nearMiddle: over / (over + under) > 0.35 && over / (over + under) < 0.5,
      named: text.includes(`- slides/${basename(slidePath(file, 2))}: `) && text.includes("with no ink"),
    }).toEqual({
      cards: 3,
      oneHeight: 1,
      fullestFree: true,
      nearMiddle: true,
      named: false,
    });
  });
});

/** A new deck with `slides` after its cover, saved whatever the save's exit: the deck and the save's receipt. */
async function saved(
  slides: readonly string[],
  onto?: string,
): Promise<{ file: string; text: string }> {
  const file = written("Deck.pptx", onto === undefined ? new Uint8Array() : readFileSync(onto));
  if (onto === undefined) {
    rmSync(file);
    await ao("new", file);
  } else await ao("open", file);
  slides.forEach((s, i) =>
    writeFileSync(join(`${file}.ao`, `slides/9${"abcdefgh"[i] ?? "z"}.md`), s),
  );
  return { file, text: (await ao("save", file)).text };
}

const rowSlide = (
  title: string,
  items: readonly (readonly string[])[],
  layout = "Title and Content",
): string =>
  `# slide · layout "${layout}"\ntitle: ${title}\n${layout === "Title Only" ? "pieces · row\n" : "content: pieces · row\n"}${items.map((c) => `- ${c.join("\n  ")}`).join("\n")}\n`;

/** Each card's line on the slide titled `title`: a rounded rectangle's. */
function cardsOf(file: string, title: string): Read[] {
  for (let n = 1; ; n++) {
    const pieces = piecesOn(file, n);
    if (pieces.some((p) => p.line.includes(title) || p.paragraphs.includes(title)))
      return pieces.filter((p) => / rounded rectangle · /u.test(p.line));
  }
}

const REVIEWED: Readonly<Record<string, readonly (readonly string[])[]>> = {
  "Cards of differing length": [
    [
      "label: Shift lead time",
      "stat: $71,000",
      "text: Each shift lead spends about forty minutes a day copying paper checks into the spreadsheet, chasing missing signatures and filing the sheets for the auditors, which the tablets remove once every station has one.",
    ],
    ["label: Write-offs", "stat: $99,000"],
    ["label: Payback", "stat: 10 months"],
  ],
  "Card orders": [
    ["text: Text first", "stat: 6.8%", "heading: Heading third", "label: Label last"],
    [
      "label: Label first",
      "text: Text before the figure",
      "stat: 42",
      "text: Text after the figure",
    ],
    ["heading: Heading only", "stat: 71%"],
  ],
  "What it pays back": [
    ["label: first-year cost", "stat: $137,700"],
    ["label: savings a year", "stat: $170,000"],
    ["label: payback", "stat: 10 months", "text: of full use"],
  ],
};
/** The row the review added to the python-pptx deck: a card with a text line beside two without. */
const ON_PYTHON_PPTX = [
  ["stat: £1,200", "label: tablets", "text: Twelve tablets with cases"],
  ["stat: £300", "label: training"],
  ["stat: 2 weeks", "label: to roll out"],
];
const PYTHON_PPTX = join(import.meta.dirname, "testing/python-pptx-notes.pptx");

describe("a row of new cards", () => {
  it("fits every card's words with the fit's band cleared, and its fullest card is not a third empty", async () => {
    const titles = Object.keys(REVIEWED);
    const ours = await saved(titles.map((t) => rowSlide(t, REVIEWED[t] ?? [])));
    const theirs = await saved([rowSlide("What it costs", ON_PYTHON_PPTX)], PYTHON_PPTX);
    const rows = [
      ...titles.map((t) => cardsOf(ours.file, t)),
      cardsOf(theirs.file, "What it costs"),
    ];
    const outcome = rows.map((cards) => {
      const boxes = cards.map((c) => BOX.exec(c.line)?.slice(1).map(Number) ?? []);
      const fullest = boxes.reduce((m, b) => ((b[2] ?? 0) < (m[2] ?? 0) ? b : m));
      return {
        cards: cards.length,
        // A card whose words fit has its line say so; a ⚑ may overflow takes that fact's place.
        fit: boxes.every((b) => b.length === 3 && !Number.isNaN(b[2])),
        fullestUnderAThird: (fullest[2] ?? 0) < (fullest[1] ?? 0) / 3,
      };
    });
    expect(outcome).toEqual(rows.map(() => ({ cards: 3, fit: true, fullestUnderAThird: true })));
  });

  it("of two parts side by side has one height, and every card's words fit", async () => {
    const long = [
      [
        "label: Shift lead time",
        "stat: $71,000",
        "text: Each shift lead spends about forty minutes a day copying paper checks",
      ],
      [
        "label: Write-offs",
        "stat: $99,000",
        "text: Avoided by catching a missed check within the hour",
      ],
    ];
    const short = [
      ["label: plants", "stat: 2"],
      ["label: chains", "stat: 3"],
      ["label: people", "stat: 410"],
    ];
    const slide = `${rowSlide("Two parts in a row", long, "Title Only")}pieces · row · beside\n${short.map((c) => `  - ${c.join("\n    ")}`).join("\n")}\n`;
    const { file } = await saved([slide]);
    const cards = cardsOf(file, "Two parts in a row");
    const heights = cards.map((c) => / h ([\d.]+)/u.exec(c.line)?.[1]);
    expect({
      cards: heights.length,
      heights: new Set(heights).size,
      fit: cards.every((c) => / · fits/u.test(c.line)),
    }).toEqual({ cards: 5, heights: 1, fit: true });
  });
});

describe("a new chip", () => {
  it("draws every part its piece is written with, and its words fit", async () => {
    const items = [
      ["chip: Pilot", "label: Label on a chip"],
      ["chip: Live", "text: Text on a chip"],
      ["chip: Planned"],
    ];
    const { file } = await saved([rowSlide("Chips with words", items)]);
    const lines = readFileSync(slidePath(file, 2), "utf8").split("\n");
    // A word drawn is on a piece's line, which an anchor starts; a line not written holds none.
    const drawn = (w: string): boolean =>
      lines.some((l) => /^\s*\{[a-z0-9]+\} /u.test(l) && l.includes(w));
    expect({
      words: ["Pilot", "Label on a chip", "Live", "Text on a chip", "Planned"].filter(
        (w) => !drawn(w),
      ),
      flags: lines.filter((l) => /⚑ (?:may )?overflow/u.test(l)),
    }).toEqual({ words: [], flags: [] });
  });
});
