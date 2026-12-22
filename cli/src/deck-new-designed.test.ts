// A new deck's pieces look designed as they are written, in the deck's own colours and in the middle of their room,
// or are a line not written.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { basename, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";

afterEach(removeCopies);

describe("a new deck's pieces", () => {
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

  const LONG =
    "Every check is written on paper at the line, carried to the office at the end of the shift, filed by the quality team and typed into a spreadsheet by hand a week later, so a gap shows up only after the batch has shipped.";

  const EMU = 914_400;

  /** A card of the deck's own: a rounded box in accent1, its heading and its words 11 pt, as another tool draws one. */
  const ownCard = (i: number): string => {
    const run = (words: string, bold: boolean): string =>
      `<a:r><a:rPr lang="en-US" sz="1100"${bold ? ' b="1"' : ""} dirty="0"><a:solidFill><a:schemeClr val="bg1"/></a:solidFill></a:rPr><a:t>${words}</a:t></a:r>`;
    return `<p:sp><p:nvSpPr><p:cNvPr id="${80 + i}" name="Card ${i}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${Math.round((0.5 + 3.1 * i) * EMU)}" y="${Math.round(4.2 * EMU)}"/><a:ext cx="${Math.round(2.8 * EMU)}" cy="${Math.round(1.8 * EMU)}"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></p:spPr><p:txBody><a:bodyPr wrap="square" anchor="t"/><a:lstStyle/><a:p>${run(`Card ${i}`, true)}</a:p><a:p>${run("A short line of the deck's own card words.", false)}</a:p></p:txBody></p:sp>`;
  };

  /** The size the deck's own cards set their words at. */
  const CARD_PT = 11;

  /** python-pptx's deck with three cards of its own on its third slide, then `slide` added after it and saved. */
  async function ownCardsDeck(slide: string): Promise<{ file: string; text: string }> {
    const fixture = readFileSync(join(import.meta.dirname, "testing/python-pptx-notes.pptx"));
    const bytes = partsRewritten(
      fixture,
      (d) => {
        const third = d.slides[2];
        return third === undefined ? [] : [third.part];
      },
      (xml) => xml.replace("</p:spTree>", `${[0, 1, 2].map(ownCard).join("")}</p:spTree>`),
    );
    const file = written("Theirs.pptx", bytes);
    await ao("open", file);
    writeFileSync(join(`${file}.ao`, "slides/03a.md"), slide);
    return { file, text: (await ao("save", file)).text };
  }

  describe("new cards on a deck with cards of its own", () => {
    const cards = (n: number, words: string): string =>
      `# slide · layout "Title and Content"\ntitle: Points\ncontent: pieces · grid 3\n${Array.from(
        { length: n },
        (_, i) => `- heading: Point ${i + 1}\n  text: ${words}`,
      ).join("\n")}\n`;

    it("that do not fit at it are a line not written, with what to write instead", async () => {
      const { file, text } = await ownCardsDeck(cards(9, `${LONG} ${LONG}`));
      const m =
        /^- slides\/03a\.md line 3: .*Not written: the pieces need [\d.]+ in with their text at ([\d.]+) pt.*expected about \d+ words fewer/mu.exec(
          text,
        );
      expect({
        named: m !== null,
        atFloor: Number(m?.[1]) >= CARD_PT && Number(m?.[1]) < FLOOR_PT,
        drawn: lines(file, 4).some((l) => / group "Pieces"/u.test(l)),
      }).toEqual({ named: true, atFloor: true, drawn: false });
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
      const fills = ovals.map((l) => / · fill (\w+)/u.exec(l)?.[1]);
      // A step's text box holds its date and its words, so its line ends with its facts, not with one paragraph's words.
      const stepBoxes = ls.filter((l) => / text box · /u.test(l) && !/: [^·]+$/u.test(l));
      const words = stepBoxes.map((l) => / · words ([^·]+)$/u.exec(l)?.[1] ?? "the usual");
      const badge = ls.find((l) => / text box · .*: (\*\*)?Decides the rest\1$/u.test(l)) ?? "";
      const b = boxOf(badge);
      const m = boxOf(ovals[2] ?? "");
      expect({
        fills,
        steps: stepBoxes.length,
        words: new Set(words).size,
        badgeAbove: b !== null && m !== null && b.y + b.h <= m.y + 0.005,
        badgeCentred: b !== null && m !== null && Math.abs(b.x + b.w / 2 - (m.x + m.w / 2)) <= 0.011,
      }).toEqual({
        fills: ["accent1", "accent1", "accent2", "accent1", "accent1"],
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
});

describe("the forms its theme.md shows", () => {
  const HEAD = "Content in the form it has";

  it("a new deck shows its forms as lines that write as they stand", async () => {
    const file = written("Forms.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const theme = (): string => readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const shown = theme().slice(theme().indexOf(HEAD)).trimEnd().split("\n").slice(1).join("\n");
    const forms = shown.split(/^[a-z][^:\n]*:$/mu).filter((f) => f.trim() !== "");
    for (const [i, form] of forms.entries())
      writeFileSync(
        join(`${file}.ao`, `slides/01${String.fromCodePoint(97 + i)}.md`),
        `# slide · layout "Title and Content"\ntitle: Form ${i + 1}\n${form.trim()}\n`,
      );
    const saved = await ao("save", file);
    expect({
      forms: forms.length,
      exit: saved.exit,
      faults: saved.text.split("\n").filter((l) => /^(?:- .*⚑|Not written|Slides this save|Slides in a row)/u.test(l)),
      after: theme().includes(HEAD),
    }).toEqual({ forms: 4, exit: 0, faults: [], after: false });
  });
});

describe("cards alone on their slide", () => {
  const CARDS = [
    "  - heading: Clay",
    "    text: Dug in March",
    "  - heading: Glaze",
    "    text: Mixed in April",
  ].join("\n");

  const STEPS = [
    "  - heading: 4 March 2031",
    "    text: Clay dug",
    "  - heading: 2 May 2031",
    "    text: Kiln lit",
    "  - heading: 9 August 2031",
    "    text: First sale",
  ].join("\n");

  const slide = (layout: string, content: string): string => `# slide · layout "${layout}"\ntitle: The year\n${content}`;

  interface Span {
    readonly top: number;
    readonly foot: number;
  }

  /** The top and the foot of the group a slide's composed pieces stand in. */
  function groupOn(file: string, n: number): Span {
    const text = readFileSync(slidePath(file, n), "utf8");
    const m = /^\{\w+\} group .*? y ([\d.]+) w [\d.]+ h ([\d.]+)/mu.exec(text);
    if (m === null) throw new Error(`slide ${n} has no group:\n${text}`);
    return { top: Number(m[1]), foot: Number(m[1]) + Number(m[2]) };
  }

  /** The content area of the starter's "Title and Content" and "Two Content" layouts. */
  const AREA = { top: 1.65, foot: 6.55 };

  describe("new cards and a new timeline", () => {
    it("stand near the middle of a content area they have to themselves, a little higher", async () => {
      const { file } = await newDeck(
        slide("Title and Content", `content: pieces · row\n${CARDS}`),
        slide("Title and Content", `content: pieces · timeline\n${STEPS}`),
      );
      const shares = [2, 3].map((n) => {
        const { top, foot } = groupOn(file, n);
        return (top - AREA.top) / (top - AREA.top + AREA.foot - foot);
      });
      expect(shares.map((s) => s > 0.3 && s < 0.5)).toEqual([true, true]);
    });
  });
});
