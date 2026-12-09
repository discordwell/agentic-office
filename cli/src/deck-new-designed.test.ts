// A new deck's pieces drawn as designed: a card's text never under the floor (14 pt, pieces/dense.ts), words that do not
// fit there named as a line not written; a timeline step marked `tone: accent` in the deck's second colour, its words
// in the slide's own and its badge above its marker; a pieces block `beside` the content's on a new slide; deck.md's
// footer on every slide whose layout has one; and a new table or chart with no box in the part of its place other
// pieces leave free. Expected values are the rules' sizes, the theme's colours as theme.md lists them, and the boxes
// the folder reads back.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { basename, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** The floor of a card's words: the starter's smallest body text, which reads from the back of a room. */
const FLOOR_PT = 14;

/** A new deck from the starter with `slides` after its cover, saved: the deck and the save's receipt and exit. */
async function newDeck(
  slides: readonly string[],
  deckMd?: (text: string) => string,
): Promise<{ file: string; text: string; exit: number }> {
  const file = written("New.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  slides.forEach((s, i) =>
    writeFileSync(join(`${file}.ao`, `slides/01${"abcdef"[i] ?? "z"}.md`), s),
  );
  if (deckMd !== undefined) {
    const at = join(`${file}.ao`, "deck.md");
    writeFileSync(at, deckMd(readFileSync(at, "utf8")));
  }
  const saved = await ao("save", file);
  return { file, ...saved };
}

const lines = (file: string, n: number): string[] =>
  readFileSync(slidePath(file, n), "utf8").split("\n");

interface Box {
  readonly x: number;
  readonly y: number;
  readonly w: number;
  readonly h: number;
}
const boxOf = (line: string): Box | null => {
  const m = / · x ([\d.]+) y ([\d.]+) w ([\d.]+) h ([\d.]+)/u.exec(line);
  return m === null ? null : { x: Number(m[1]), y: Number(m[2]), w: Number(m[3]), h: Number(m[4]) };
};

/** A theme colour's six hex digits as theme.md lists them. */
const colourOf = (file: string, slot: string): string =>
  new RegExp(`\\b${slot} ([0-9A-F]{6})\\b`, "u").exec(
    readFileSync(join(`${file}.ao`, "theme.md"), "utf8"),
  )?.[1] ?? "";

const LONG =
  "Every check is written on paper at the line, carried to the office at the end of the shift, filed by the quality team and typed into a spreadsheet by hand a week later, so a gap shows up only after the batch has shipped.";

describe("a card's text", () => {
  it("is never set under the floor: cards that do not fit at it are a line not written, with what to write instead", async () => {
    const items = Array.from(
      { length: 8 },
      (_, i) => `- heading: Point ${i + 1}\n  text: ${LONG}`,
    ).join("\n");
    const { file, text } = await newDeck([
      `# slide · layout "Title and Content"\ntitle: Eight long points\ncontent: pieces · grid 4\n${items}\n`,
    ]);
    const unwritten = new RegExp(
      `^- slides/01a\\.md line 3: .*Not written: the pieces need [\\d.]+ in with their text at 15 pt.*expected fewer words a piece \\(the rest in the slide's notes\\)`,
      "mu",
    );
    expect({
      named: unwritten.test(text),
      drawn: lines(file, 2).some((l) => / group "Pieces"/u.test(l)),
    }).toEqual({ named: true, drawn: false });
  });

  it("that fits at the floor is drawn at it or larger", async () => {
    const items = Array.from(
      { length: 6 },
      (_, i) => `- heading: Point ${i + 1}\n  text: ${LONG.slice(0, 120)}`,
    ).join("\n");
    const { file } = await newDeck([
      `# slide · layout "Title and Content"\ntitle: Six points\ncontent: pieces · grid 3\n${items}\n`,
    ]);
    const sizes = lines(file, 2).flatMap((l) =>
      / rounded rectangle · /u.test(l)
        ? [Number(/ · text ([\d.]+)(?:–[\d.]+)? pt/u.exec(l)?.[1])]
        : [],
    );
    expect({ cards: sizes.length, least: Math.min(...sizes) >= FLOOR_PT }).toEqual({
      cards: 6,
      least: true,
    });
  });
});

describe("a timeline step marked `tone: accent`", () => {
  it("draws its marker in the deck's second colour, its words in the slide's colours, and its badge above its marker", async () => {
    const steps = ["26 February", "15 March", "30 April", "7 June", "2 August"].map(
      (d, i) =>
        `  - heading: ${d}\n    text: Step ${i + 1}${i === 2 ? "\n    tone: accent\n    badge: Decides the rest" : ""}`,
    );
    const { file } = await newDeck([
      `# slide · layout "Title Only"\ntitle: The plan\npieces · timeline\n${steps.join("\n")}\n`,
    ]);
    const ls = lines(file, 2);
    const ovals = ls.filter((l) => / oval · /u.test(l));
    const fills = ovals.map((l) => / · fill ([0-9A-F]{6})/u.exec(l)?.[1]);
    // A step's text box holds its date and its words, so its line ends with its facts, not with one paragraph's words.
    const stepBoxes = ls.filter((l) => / text box · /u.test(l) && !/: [^·]+$/u.test(l));
    const words = stepBoxes.map((l) => / · words ([^·]+)$/u.exec(l)?.[1] ?? "the usual");
    const badge = ls.find((l) => / text box · .*: (\*\*)?Decides the rest\1$/u.test(l)) ?? "";
    const b = boxOf(badge);
    const m = boxOf(ovals[2] ?? "");
    const [accent1, accent2] = [colourOf(file, "accent1"), colourOf(file, "accent2")];
    expect({
      fills,
      steps: stepBoxes.length,
      words: new Set(words).size,
      badgeAbove: b !== null && m !== null && b.y + b.h <= m.y + 0.005,
      badgeCentred: b !== null && m !== null && Math.abs(b.x + b.w / 2 - (m.x + m.w / 2)) <= 0.011,
    }).toEqual({
      fills: [accent1, accent1, accent2, accent1, accent1],
      steps: 5,
      words: 1,
      badgeAbove: true,
      badgeCentred: true,
    });
  });
});

describe("a pieces block `beside` a new slide's content pieces", () => {
  it("is drawn in the content's row, right of it", async () => {
    const { file, text } = await newDeck([
      [
        '# slide · layout "Title and Content"',
        "title: A figure beside its causes",
        "content: pieces · column",
        "- stat: 6.8%",
        "  text: of checks missed or late",
        "  chip: Target: under 1%",
        "  tone: dark",
        "pieces · column · beside",
        "- icon: triangle-alert\n  heading: A customer noticed\n  text: A major finding in November.",
        "- icon: trash-2\n  heading: Product written off\n  text: Held batches passed their shelf life.",
        "- icon: clock\n  heading: Time on paperwork\n  text: About 50 minutes a shift.",
        "",
      ].join("\n"),
    ]);
    const ls = lines(file, 2);
    const cards = ls.filter(
      (l) => / rounded rectangle · .* · (?:fits|overflows)/u.test(l) && / · text /u.test(l),
    );
    const panel = boxOf(cards.find((l) => /6\.8%/u.test(ls[ls.indexOf(l) + 1] ?? "")) ?? "");
    const rows = cards
      .map(boxOf)
      .filter((b): b is Box => b !== null && b !== panel && b.x !== panel?.x);
    expect({
      written: !/Not written/u.test(text),
      groups: ls.filter((l) => / group "Pieces"/u.test(l)).length,
      rows: rows.length,
      right: panel !== null && rows.every((r) => r.x >= panel.x + panel.w),
      level: panel !== null && Math.min(...rows.map((r) => r.y)) === panel.y,
    }).toEqual({ written: true, groups: 1, rows: 3, right: true, level: true });
  });
});

const FOOTER = "Acme · Plan review · 4 February";
const footerLines = (file: string, n: number): string[] =>
  lines(file, n).filter((l) => /^\{[a-z0-9]+\} footer · /u.test(l));

describe("deck.md's footer", () => {
  it("goes on every slide whose layout has one, those made before it and after it", async () => {
    const one = '# slide · layout "Title and Content"\ntitle: Made first\ncontent:\n  A point\n';
    const { file } = await newDeck([one]);
    const at = join(`${file}.ao`, "deck.md");
    writeFileSync(at, readFileSync(at, "utf8").replace(/^footer: .*$/mu, `footer: ${FOOTER}`));
    writeFileSync(
      join(`${file}.ao`, "slides/02a.md"),
      '# slide · layout "Content and Takeaway"\ntitle: Made with it\ncontent:\n  A point\ntakeaway: One line\n',
    );
    const second = await ao("save", file);
    writeFileSync(
      join(`${file}.ao`, "slides/03a.md"),
      '# slide · layout "Two Content"\ntitle: Made after it\nleft:\n  One side\nright:\n  The other\n',
    );
    const third = await ao("save", file);
    expect({
      saved: [second.exit, third.exit],
      cover: footerLines(file, 1).length,
      slides: [2, 3, 4].map((n) => footerLines(file, n).map((l) => l.replace(/^.*: /u, ""))),
      deckMd: new RegExp(`^footer: ${FOOTER}$`, "mu").test(readFileSync(at, "utf8")),
    }).toEqual({
      saved: [0, 0],
      cover: 0,
      slides: [[FOOTER], [FOOTER], [FOOTER]],
      deckMd: true,
    });
  });

  it("changed, changes the words of every footer the slides show", async () => {
    const one = '# slide · layout "Title and Content"\ntitle: A slide\ncontent:\n  A point\n';
    const { file } = await newDeck([one, one.replace("A slide", "Another")], (t) =>
      t.replace(/^footer: .*$/mu, `footer: ${FOOTER}`),
    );
    const at = join(`${file}.ao`, "deck.md");
    const next = "Acme · Board, 11 March";
    writeFileSync(at, readFileSync(at, "utf8").replace(/^footer: .*$/mu, `footer: ${next}`));
    const saved = await ao("save", file);
    expect({
      saved: saved.exit,
      slides: [2, 3].map((n) => footerLines(file, n).map((l) => l.replace(/^.*: /u, ""))),
    }).toEqual({ saved: 0, slides: [[next], [next]] });
  });
});

/**
 * Slide 2 holds a text box across the content area from its top, `sentences` long and `h` in high; then a new piece
 * with no box goes on it. The fit's ink is the lines the words cover.
 */
async function underWords(
  sentences: number,
  h: number,
  piece: string,
): Promise<{ file: string; text: string }> {
  const words = "A line of words that runs across the whole slide. ".repeat(sentences).trim();
  const { file } = await newDeck([
    `# slide · layout "Title Only"\ntitle: Words first\ntext box · x 0.60 y 1.90 w 12.13 h ${h.toFixed(2)}: ${words}\n`,
  ]);
  const path = slidePath(file, 2);
  const now = readFileSync(path, "utf8");
  writeFileSync(path, now.replace(/^notes \{/mu, `${piece}\nnotes {`));
  return { file, text: (await ao("save", file)).text };
}

describe("a new table or chart with no box", () => {
  it("takes the part of its place that the slide's words leave free", async () => {
    const { file, text } = await underWords(
      2,
      0.9,
      "table\n  | Option | Cost |\n  | A | $62,000 |\n  | B | $96,500 |",
    );
    const ls = lines(file, 2);
    const words = boxOf(ls.find((l) => / text box · /u.test(l)) ?? "");
    const table = boxOf(ls.find((l) => / table \d+ × \d+ · /u.test(l)) ?? "");
    expect({
      written: !/Not written/u.test(text),
      below: words !== null && table !== null && table.y >= words.y + 0.25,
    }).toEqual({ written: true, below: true });
  });

  it("is a line not written where that part is lower than a chart needs", async () => {
    const { file, text } = await underWords(
      16,
      3.2,
      'chart column\n  categories: A · B\n  series "Cost": 62000 · 96500',
    );
    expect({
      named: new RegExp(
        `^- slides/${basename(slidePath(file, 2))} line \\d+: .*Not written: a chart needs 2\\.40 in, and the slide's other pieces leave [\\d.]+ in of its place free`,
        "mu",
      ).test(text),
      drawn: lines(file, 2).some((l) => / chart, /u.test(l)),
    }).toEqual({ named: true, drawn: false });
  });
});
