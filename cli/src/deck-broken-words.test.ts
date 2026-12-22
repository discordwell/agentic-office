// A word drawn broken because its box, its card or its column is too narrow is named with the width that holds it,
// for as long as it stands so.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, type GPiece, writePptx } from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import { withPart } from "./testing/book-part.ts";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

describe("in a card", () => {
  it("names a word a narrow card breaks inside itself, with what gives it room", async () => {
    const file = written("moor walk.pptx", new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
    const card = (heading: string, icon: string, text: string): string =>
      `  - heading: ${heading}\n    icon: ${icon}\n    text: ${text}\n`;
    writeFileSync(
      join(`${file}.ao`, "slides/02a.md"),
      `# slide · layout "${layout}"\ntitle: five tips for a moor walk\ncontent: pieces · row · join arrow\n${[
        card("pack two maps", "map", "paper first"),
        card("check the tides", "waves", "low water only"),
        card("carry spare socks", "footprints", "wet feet tire"),
        card("ring the lamplightersandchimneysweepers first", "phone", "they know the paths"),
        card("leave a note", "sticky-note", "say when back"),
      ].join("")}`,
    );
    const saved = (await ao("save", file)).text;
    expect(saved).toMatch(
      /⚑ "ring the lamplightersandchimneysweepers first" breaks "lamplightersandchimneysweepers" inside the word, which is wider than its box: give it a larger w or a smaller `text N pt`/u,
    );
    expect(saved).not.toMatch(/"ring the lamplightersandchimneysweepers first" leaves /u);
    expect(saved).not.toMatch(/alone on its last line/u);
  });
});

describe("in every save until it fits", () => {
  const NOTES = /^notes /u;

  const quay = (): string =>
    written(
      "Quay.pptx",
      smallDeck("Quay", [{ layout: "Title Only", pieces: [titleOf("Lorries"), boxOf("Weigh", 2, "Weigh it at the gate")] }]),
    );

  const label = (words: string, w: string, h = "0.25"): string =>
    `text box · x 9.00 y 4.20 w ${w} h ${h} · text 9 pt: ${words}`;

  const add = (file: string, line: string): void => edit(file, 1, NOTES, (l) => `${line}\n${l}`);

  /** A saved deck's last list, the ⚑ lines of its slide, and the label's own line. */
  const last = (text: string): string[] => {
    const at = text.split("\n").findLastIndex((l) => l.startsWith("Faults new since ao open") || l.startsWith("No fault new"));
    return text.split("\n").slice(at);
  };

  const linesOf = (file: string): string[] => readFileSync(slidePath(file, 1), "utf8").split("\n");

  const ownLine = (file: string, words: string): string => linesOf(file).find((l) => l.includes(" text box · ") && l.endsWith(`: ${words}`)) ?? "";

  describe("a word broken inside itself", () => {
    it("is named by every save until its box holds it, and before the close", async () => {
      const file = quay();
      await ao("open", file);
      add(file, label("No", "0.28"));
      const first = last((await ao("save", file)).text);
      expect(first).toHaveLength(2);
      expect(first[1]).toMatch(/: ⚑ "No" breaks "No" inside the word, which is wider than its box: .*`w (\d\.\d\d)` keeps it whole/u);
      expect(ownLine(file, "No")).not.toContain("fits");
      edit(file, 1, /Weigh it at the gate$/u, (l) => l.replace("Weigh it", "Weigh them"));
      expect(last((await ao("save", file)).text)).toEqual([first[0], expect.stringContaining('breaks "No" inside the word')]);
      const held = await ao("close", file);
      expect(held.exit).toBe(1);
      expect(held.text).toMatch(/- slide 1, text box "No": its word "No" is broken over two lines\. In slides\/01-\w+\.md line \d+ write `w \d\.\d\d` for `w 0\.28`, which keeps it whole; else a smaller `text N pt`\./u);
      const w = /`w (\d\.\d\d)` for/u.exec(held.text)?.[1] ?? "";
      edit(file, 1, / w 0\.28 /u, (l) => l.replace(" w 0.28 ", ` w ${w} `));
      expect(last((await ao("save", file)).text)).toEqual(["No fault new since ao open is left in the file."]);
      expect(linesOf(file).join("\n")).not.toContain("inside the word");
    });

    it("is named so in a table's column that a later save leaves as it is", async () => {
      const file = quay();
      await ao("open", file);
      add(file, "table · x 1.00 y 4.00 w 5.00 h 1.20 · widths 0.60, 4.40 in\n  | Chrysanthemums | Bed |\n  | March | Wall |");
      await ao("save", file);
      edit(file, 1, /Weigh it at the gate$/u, (l) => l.replace("Weigh it", "Weigh them"));
      expect(last((await ao("save", file)).text)[1]).toMatch(/: ⚑ column 1 breaks "Chrysanthemums" inside the word/u);
    });

    it("is none where the words are of a script that breaks between any two characters", async () => {
      const file = quay();
      await ao("open", file);
      add(file, label("五金店今天开门到晚上八点", "0.80", "1.60"));
      add(file, label("เรือออกจากท่าตอนเช้าทุกวัน", "0.80", "1.60").replace("x 9.00", "x 11.00"));
      const saved = await ao("save", file);
      expect(saved.exit).toBe(0);
      expect(saved.text).toContain("五金店");
      expect(saved.text).not.toContain("inside the word");
    });
  });
});

describe("up the side of a box or cell", () => {
  const SLIDE = "ppt/slides/slide1.xml";

  /** A deck of one slide with this piece, the first `from` of its XML written as `to`, opened. */
  async function opened(piece: GPiece, from: string, to: string): Promise<string> {
    const bytes = smallDeck("Tide work", [{ layout: "Title Only", pieces: [titleOf("Tide work"), piece] }]);
    const file = written("Tides.pptx", withPart(bytes, SLIDE, from, to));
    expect((await ao("open", file)).exit).toBe(0);
    return file;
  }

  /** A label of 14 pt Calibri up the side of a box half an inch wide and `h` inches high. */
  const labelled = (text: string, h: number): Promise<string> =>
    opened(
      { kind: "shape", name: "Side", textBox: true, box: box(1, 1.5, 0.5, h), body: { wrap: "none", paras: [{ runs: [{ text, size: 14 }] }] } },
      ' wrap="none"',
      ' wrap="square" vert="vert270"',
    );

  const upright = (file: string): string[] =>
    readFileSync(slidePath(file, 1), "utf8").split("\n").flatMap((l) => (/⚑ .*upright/u.test(l) ? [l.trim()] : []));

  /** One line of the slide rewritten by `to` and saved: its ⚑ lines on upright words, and what the receipt says. */
  async function saved(file: string, find: RegExp, to: (line: string) => string) {
    edit(file, 1, find, to);
    const said = await ao("save", file);
    expect(said.exit).toBe(0);
    return { flags: upright(file), text: said.text };
  }

  const reworded = (words: string) => (l: string): string => l.replace(/\w+$/u, words);

  const NEW = "Faults new since ao open";

  const BROKEN =
    '⚑ "Wednesday" breaks "Wednesday" inside the word, which is longer than its upright box: give it a larger h or a smaller `text N pt`; `h 1.24` keeps it whole';

  describe("an upright label", () => {
    it("is named where a save's word breaks in its box, until the h named holds it", async () => {
      const file = await labelled("Tides", 0.9);
      expect(upright(file)).toEqual([]);
      const cut = await saved(file, /Tides$/u, reworded("Wednesday"));
      expect(cut.flags).toEqual([BROKEN]);
      expect(cut.text).toContain(`text box: ${BROKEN}`);
      const held = await ao("close", file);
      expect(held.text).toMatch(/text box "Wednesday": its word "Wednesday" is broken over two lines\. In \S+ line \d+ write `h 1\.24` for `h 0\.90`, which keeps it whole; else /u);
      const mended = await saved(file, /Wednesday$/u, (l) => l.replace("h 0.90", "h 1.24"));
      expect(mended.flags).toEqual([]);
      expect(mended.text).not.toContain(NEW);
    });
  });

  describe("a table's upright cells", () => {
    /** A table of two columns `w` wide with its first cell turned, its foot at `y` + `h`. */
    const table = (first: string, y: number, w: number, h: number): Promise<string> =>
      opened(
        { kind: "table", name: "Week", box: box(1, y, w, h), rows: [[first, "Net loft"], ["Boats", "Slip"]] },
        "<a:tcPr/>",
        '<a:tcPr vert="vert270"/>',
      );

    it("are named by their column, with the h of the table that holds them", async () => {
      const file = await table("Tides", 1.5, 3, 1.6);
      const cut = await saved(file, /Tides/u, (l) => l.replace("Tides", "Wednesday"));
      expect(cut.flags).toEqual([
        '⚑ column 1 breaks "Wednesday" inside the word, which is longer than its upright cell: give it a larger h or a smaller `text N pt`; `h 3.11` keeps it whole',
      ]);
      expect((await saved(file, /^\{\w+\} table/u, (l) => l.replace("h 1.60", "h 3.11"))).flags).toEqual([]);
    });

    it("ask no width of their column for a word that has its room along them", async () => {
      const file = await table("Chrysanthemums", 1.5, 1.4, 4.4);
      // "Boats" under it does: the width it needs is its own.
      expect(readFileSync(slidePath(file, 1), "utf8")).toMatch(/⚑ column 1 breaks "Boats" inside the word, which needs a column 0\.85 in wide/u);
    });
  });
});

describe("a figure and its unit", () => {
  it("flags a figure its narrowed box breaks from its unit, with the width that joins them", async () => {
    const file = written("Brindlemere figures.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(
      join(`${file}.ao`, "slides", "02.md"),
      [
        '# slide · layout "Title Only"',
        "title: Brindlemere figures",
        "text box · x 0.60 y 2.20 w 2.60 h 2.40 · text 40 pt: **19.6 km**",
        "",
      ].join("\n"),
    );
    const first = (await ao("save", file)).text;
    expect(first).not.toContain("from its unit");
    edit(file, 2, /19\.6 km/u, (l) => l.replace("w 2.60", "w 1.70"));
    const second = (await ao("save", file)).text;
    const flag = second.split("\n").find((l) => l.includes("from its unit")) ?? "";
    expect(flag).toMatch(
      /⚑ "19\.6 km" breaks "19\.6" from its unit "km" onto the next line: w \d\.\d\d keeps them on one line$/u,
    );
    expect(second).toContain("each new ⚑ listed above is still to answer");
  });
});

describe("a column made narrower", () => {
  const HEAD = "Reach (leagues)";

  const WRAP = "every other cell of its column takes one";

  /** One slide: a table of four columns 2.88 in wide, each cell on one line. */
  const reaches = (): Uint8Array =>
    writePptx({
      title: "Towrope reaches",
      theme: {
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
      },
      sectionTitleSize: 40,
      slides: [
        {
          layout: "Title Only",
          pieces: [
            {
              kind: "shape",
              name: "Title 1",
              ph: { type: "title", idx: 0 },
              body: { paras: [{ runs: [{ text: "The towrope reaches" }] }] },
            },
            {
              kind: "table",
              name: "Table 2",
              box: box(0.9, 1.7, 11.52, 1.5),
              rows: [
                ["Run", HEAD, "Lighters", "Load"],
                ["Run 3", "14.2", "3", "193.1"],
                ["Run 7", "18.9", "4", "225.3"],
              ],
            },
          ],
        },
      ],
      charts: [],
      media: [],
    });

  /** The deck opened, its table's widths set to `widths` and saved: the receipt and the slide's file after. */
  async function resized(name: string, widths: string): Promise<{ said: string; now: string }> {
    const file = written(name, reaches());
    await ao("open", file);
    const path = slidePath(file, 1);
    const opened = readFileSync(path, "utf8");
    expect(opened).toMatch(/ · widths 2\.88, 2\.88, 2\.88, 2\.88 in\b/u);
    expect(opened).not.toContain(WRAP);
    writeFileSync(path, opened.replace("widths 2.88, 2.88, 2.88, 2.88 in", `widths ${widths} in`));
    const s = await ao("save", file);
    expect(s.text).toContain(`columns set to ${widths} in`);
    return { said: s.text, now: readFileSync(path, "utf8") };
  }

  it("names a cell its narrowed column makes take more than one line", async () => {
    const { said, now } = await resized("Towrope reaches.pptx", "4.40, 1.35, 2.90, 2.87");
    const flag = new RegExp(`⚑ cell \\{[a-z0-9]+\\} "Reach \\(leagues\\)" takes [2-9] lines where ${WRAP}`, "u");
    expect({ said: flag.test(said), now: flag.test(now) }).toEqual({ said: true, now: true });
  });
});
