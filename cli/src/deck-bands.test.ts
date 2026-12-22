// A save names each band of a slide's content area with no ink, a third of the area's height or more, with its size in
// inches, on the slides it added or whose pieces it moved; none on a full slide, a cover, under a full-bleed picture,
// or after a save that changed only words. An outline and a level line are ink, and no other line of the receipt names
// the same empty space. New decks from the starter, their pictures dark to every edge; each expected value is a
// picture's, a card group's, a rule's or the content area's box, as the slide's own lines give them.
import { copyFileSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { basename, dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { levelRuleOn, outlinedCardsOn } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { bandPng } from "./testing/png.ts";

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

  it("names none on a full slide, a cover, or a slide under a full-bleed picture", async () => {
    const { file, text } = await newDeck(SLIDES);
    const named = bands(text);
    expect({
      full: named.has(fileOf(file, 2)),
      bleed: named.has(fileOf(file, 6)),
      cover: named.has(fileOf(file, 7)),
      others: named.size,
    }).toEqual({ full: false, bleed: false, cover: false, others: 3 });
  });
});

describe("a save's receipt of a slide it had added", () => {
  it("names the band again where a piece moved, and not where only words changed", async () => {
    const { file } = await newDeck([SLIDES[0] ?? "", SLIDES[1] ?? ""]);
    edit(file, 3, /^\{[a-z0-9]+\} title\b/u, (l) => l.replace(/: .*$/u, ": A band, retitled"));
    const words = bands((await ao("save", file)).text);
    edit(file, 3, /^\{[a-z0-9]+\} picture\b/u, (l) => l.replace(/ y 1\.85 /u, " y 5.55 "));
    const moved = bands((await ao("save", file)).text);
    const area = boxOn(file, 2, /\bchart\b/u);
    expect({ words: words.size, moved: moved.get(fileOf(file, 3)) }).toEqual({
      words: 0,
      moved: `${f2(5.55 - area.y)} in with no ink above its pieces (y ${f2(area.y)} to 5.55 in), of its content area's ${f2(area.h)} in height`,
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
    const [group, rule] = [/^\{[a-z0-9]+\} group "Cards" · x/u, /^\{[a-z0-9]+\} connector · x/u];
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

describe("a save's receipt of a slide's empty space", () => {
  it("names each empty space once, with one thing to do", async () => {
    const { file } = await newDeck([
      `# slide · layout "Title and Content"\ntitle: Savings in words\n${CHART}\n`,
    ]);
    // The chart taken out and its figures put in words, which end high on the slide.
    const path = slidePath(file, 2);
    const lines = readFileSync(path, "utf8").split("\n");
    const at = lines.findIndex((l) => /^\{[a-z0-9]+\} content · chart\b/u.test(l));
    // The chart's line and its lines under it, up to the notes' line.
    const end = lines.findIndex((l, i) => i > at && !l.startsWith(" "));
    lines.splice(
      at,
      end - at,
      "text box · x 0.92 y 2.00 w 11.50 h 0.80: Savings rose from 10 in year 1 to 20 in year 2",
    );
    writeFileSync(path, lines.join("\n"));
    const words = (await ao("save", file)).text;
    edit(file, 2, /^\{[a-z0-9]+\} text box\b/u, (l) =>
      l.replace(/ x 0\.92 /u, " x 0.97 ").replace(/(h [\d.]+)/u, "$1 · text 10 pt"),
    );
    const smaller = (await ao("save", file)).text;
    const said = (receipt: string): string[] =>
      receipt
        .split("\n")
        .filter(
          (l) => l.includes(fileOf(file, 2)) && /no ink|is empty|free under the content/u.test(l),
        );
    expect({ words: said(words), smaller: said(smaller) }).toEqual({
      words: [`- ${fileOf(file, 2)}: ${bands(words).get(fileOf(file, 2)) ?? "no band"}`],
      smaller: [`- ${fileOf(file, 2)}: ${bands(smaller).get(fileOf(file, 2)) ?? "no band"}`],
    });
  });
});
