// What a save cannot read on a new piece's line is named and stays in the folder as it was typed, and nothing of it
// is made.
import { readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, type GPiece, writePptx } from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";

afterEach(removeCopies);

describe("words at the end of its line", () => {
  const PLAIN = '# slide · layout "Title Only"\ntitle: Kilns fired';

  const BOX = "x 0.92 y 2.00 w 6.00 h 2.40";

  const CHART = ["  categories: Bisque · Glaze", '  series "Small": 4 · 5', '  series "Large": 2 · 3', "  alt: Firings by kiln"];

  const TABLE = ["  | Kiln | Firings |", "  | Small | 4 |"];

  const PIECES = ["  - heading: Bisque", "    text: Four firings", "  - heading: Glaze", "    text: Five firings"];

  /** The save of a deck whose second slide has these lines added, and that slide's file as the save leaves it. */
  async function added(...lines: string[]): Promise<{ readonly said: string; readonly slide: string; readonly file: string }> {
    const { file } = await newDeck(PLAIN);
    const path = slidePath(file, 2);
    writeFileSync(path, readFileSync(path, "utf8").replace(/^notes/mu, `${lines.join("\n")}\nnotes`));
    const said = (await ao("save", file)).text;
    return { said, slide: readFileSync(slidePath(file, 2), "utf8"), file };
  }

  describe("a new line's words that it does not take", () => {
    it.each([
      ["chart", `chart column · ${BOX} · Damsons`, CHART],
      ["pieces, words after a colon", `pieces · row · ${BOX}: Damsons`, PIECES],
    ])("refuses a %s line by them, and keeps the line", async (_, line, under) => {
      const s = await added(line, ...under);
      expect(s.said).toMatch(/line \d+: not written: "Damsons".* is no (?:fact|part) .*(?:line|table)/u);
      expect(s.said).not.toContain("read back after the save");
      expect(s.slide).toContain(line);
    });
  });

  describe("a new chart's line that says its series stack", () => {
    it.each([
      [`chart column · ${BOX} · 100% stacked`, "100% stacked"],
    ])("makes it so: %s", async (line, stack) => {
      const s = await added(line, ...CHART);
      expect(s.said).not.toContain("Not written");
      expect(s.slide).toMatch(new RegExp(`^  ${stack}$`, "mu"));
    });

    it("takes a line copied from a chart that stands, its title's words no fact of it", async () => {
      const line = `chart, clustered column, "Stacked · by kiln", 2 series × 2 categories · ${BOX}`;
      const s = await added(line, ...CHART);
      expect(s.said).toContain("a column chart added");
      expect(s.slide).not.toMatch(/^ {2}stacked$/mu);
    });
  });

  it("says a deleted table stays since the pieces in its place are not written", async () => {
    const { file } = await newDeck(`${PLAIN}\ntable · ${BOX}\n${TABLE.join("\n")}`);
    const path = slidePath(file, 2);
    const text = readFileSync(path, "utf8").replace(/^\{\w+\} table[\s\S]*?(?=^\{|^notes)/mu, "");
    const pieces = [`pieces · row · ${BOX} · Damsons`, "  - heading: Kiln", "    text: Firings"].join("\n");
    writeFileSync(path, text.replace(/^notes/mu, `${pieces}\nnotes`));
    expect((await ao("save", file)).text).toContain("since the pieces written in its place are not written: it is back");
  });
});

describe("words with no colon", () => {
  const chip = (name: string, x: number, text: string): GPiece => ({
    kind: "shape",
    name,
    geom: "roundRect",
    box: box(x, 1, 1, 0.4),
    fill: { rgb: "FFFFFF" },
    body: { paras: [{ runs: [{ text, size: 12, color: { rgb: "7F7F7F" } }] }] },
  });

  const bar = (name: string, x: number): GPiece => ({
    kind: "shape",
    name,
    geom: "rect",
    box: box(x, 1.6, 0.5, 0.1),
    fill: { rgb: "BBBBBB" },
  });

  /** One slide: a group of two chips of words, "Withy" and "Teasel", and two bars with none, with room to their right. */
  const chips = (): Uint8Array =>
    writePptx({
      title: "Skerrow tally",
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
              body: { paras: [{ runs: [{ text: "Skerrow tally" }] }] },
            },
            {
              kind: "group",
              name: "chips",
              box: box(1, 1, 9, 0.7),
              children: [
                bar("bar one", 1),
                bar("bar two", 2),
                chip("chip one", 1, "Withy"),
                chip("chip two", 2.2, "Teasel"),
              ],
            },
          ],
        },
      ],
      charts: [],
      media: [],
    });

  async function opened(): Promise<string> {
    const file = written("Skerrow.pptx", chips());
    expect((await ao("open", file)).exit).toBe(0);
    return file;
  }

  /** The lines typed under the chip that holds "Teasel", in the group. */
  const under = (file: string, ...lines: string[]): void =>
    edit(file, 1, /rounded rectangle .*: Teasel$/u, (l) => [l, ...lines].join("\n"));

  it.each([
    ["after its box", " · Oxlip", "… · x 4.00 y 1.00 w 1.00 h 0.40: Oxlip"],
  ])("refuses a new member's words with no colon %s, and leaves the deck as it is", async (_, end, as) => {
    const file = await opened();
    const was = readFileSync(file);
    under(file, `  rounded rectangle · x 4.00 y 1.00 w 1.00 h 0.40${end}`);
    const saved = await ao("save", file);
    const words = as.slice(as.indexOf(": ") + 2);
    expect(saved.text).toContain(
      `not written: \`${words}\` is no fact of a piece: a piece's words go after a colon, as \`${as}\``,
    );
    expect(saved.text).not.toContain("read back");
    expect(readFileSync(file).equals(was)).toBe(true);
  });

  it("refuses a new member with no words under one that holds some, and takes one under a bar with none", async () => {
    const file = await opened();
    under(file, "  rounded rectangle · x 4.00 y 1.00 w 1.00 h 0.40");
    edit(file, 1, /rectangle · x 2\.00 y 1\.60 /u, (l) => `${l}\n  rectangle · x 4.00 y 1.60 w 0.50 h 0.10`);
    const saved = await ao("save", file);
    expect(saved.text).toMatch(
      /not written: a new member is a copy of \{[a-z0-9]+\}, the rounded rectangle above it, which holds words, and this line gives none: write them after a colon, as `… · x 4\.00 y 1\.00 w 1\.00 h 0\.40: words`/u,
    );
    expect(saved.text).not.toContain("read back");
    expect(await reread(file, 1)).toMatch(/^ {2}\{[a-z0-9]+\} rectangle · x 4\.00 y 1\.60 w 0\.50 h 0\.10\b/mu);
  });

  it.each([
    ["<b>Oxlip</b>", "**Oxlip**"],
  ])("writes a new text box's words typed %s, which the file shows as %s", async (typed, shown) => {
    const file = await opened();
    pieceAdded(file, 1, `text box · x 1.00 y 3.00 w 4.00 h 0.50: ${typed}`);
    const saved = await ao("save", file);
    expect(saved.text).toMatch(/^Saved Skerrow\.pptx: 1 change written\./mu);
    expect(saved.text).not.toContain("ot written");
    expect(await reread(file, 1)).toContain(`: ${shown}\n`);
  });
});

describe("a pieces block", () => {
  const notWritten = (text: string, line: number): boolean =>
    new RegExp(`^- slides/\\S+ line ${line}: not written: `, "mu").test(text);

  /** The lines of `text` from the first that equals `first`, as many as `count`. */
  function from(text: string, first: string, count: number): string[] {
    const lines = text.split("\n");
    const at = lines.indexOf(first);
    return at < 0 ? [] : lines.slice(at, at + count);
  }

  async function newDeck(): Promise<string> {
    const file = written("New.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    return file;
  }

  describe("a pieces block on a new slide that the save does not write", () => {
    it("keeps its lines in order on the slide made, names the line, and is written once that line is fixed", async () => {
      const file = await newDeck();
      writeFileSync(
        join(`${file}.ao`, "slides/01a.md"),
        [
          '# slide · layout "Title and Content"',
          "title: Two figures on one card",
          "content: pieces · row",
          "- stat: 6.8%",
          "  size: target 2%",
          "  label: missing or late",
          "",
        ].join("\n"),
      );
      const first = await ao("save", file);
      const made = readFileSync(slidePath(file, 2), "utf8");
      // The block as the new slide's file was read: its items under its line.
      const block = [
        "pieces · row",
        "  - stat: 6.8%",
        "    size: target 2%",
        "    label: missing or late",
      ];
      const kept = from(made, "pieces · row", 4);
      writeFileSync(slidePath(file, 2), made.replace("    size: target 2%", "    text: target 2%"));
      const second = await ao("save", file);
      const cards = readFileSync(slidePath(file, 2), "utf8").split("\n");
      // A word drawn is on a piece's line, which an anchor starts; a line not written holds none.
      const drawn = (w: string): boolean =>
        cards.some((l) => /^\s*\{[a-z0-9]+\} /u.test(l) && l.includes(w));
      expect({
        named: notWritten(first.text, 5),
        kept,
        written: !/Not written/u.test(second.text),
        words: ["6.8%", "target 2%", "missing or late"].every(drawn),
      }).toEqual({ named: true, kept: block, written: true, words: true });
    });
  });
});

describe("rows under a placeholder's line", () => {
  const ROWS = "  | Hawser | Ends |\n  | Manila | 4 |\n  | Coir | 9 |\n";

  async function deck(name: string, content: string): Promise<string> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const layout =
      /^- "([^"]+)": title, content · /mu.exec(readFileSync(join(`${file}.ao`, "theme.md"), "utf8"))?.[1] ?? "";
    writeFileSync(join(`${file}.ao`, "slides", "02.md"), `# slide · layout "${layout}"\ntitle: ${name.replace(".pptx", "")}\n${content}`);
    expect((await ao("save", file)).exit).toBe(0);
    return file;
  }

  it("names the table line for rows under an anchorless content line on an empty placeholder", async () => {
    const file = await deck("Hawser ends.pptx", "");
    const path = slidePath(file, 2);
    writeFileSync(path, readFileSync(path, "utf8").replace(/^notes /mu, `content · widths 4.00, 3.00 in\n${ROWS}notes `));
    const out = (await ao("save", file)).text;
    expect(out).not.toMatch(/no empty content placeholder to take the words/u);
    expect(out).toContain("write `table · widths 4.00, 3.00 in` in place of this line");
    writeFileSync(path, readFileSync(path, "utf8").replace("content · widths 4.00", "table · widths 4.00"));
    const made = (await ao("save", file)).text;
    expect(made).toMatch(/a table of 3 rows added/u);
    expect(readFileSync(path, "utf8")).toMatch(/^\{[a-z0-9]+\} content · table 3 × 2 · .*widths 4\.00, 3\.00 in$/mu);
  });
});

describe("a size on a pieces block's line", () => {
  const BLOCK = ["content · text 14 pt · words tx1 on bg2: pieces · row", "- heading: Thwart", "  text: mended in May", "- heading: Rowlock", "  text: mended in June"];

  const NOTE =
    "`text 14 pt`, `words tx1 on bg2` are not written: a pieces block takes no such fact; ao gives its pieces one look and one " +
    "size that fits their place, and each piece's own line takes another once it is saved";

  async function made(slide: readonly string[]): Promise<{ readonly file: string; readonly exit: number; readonly text: string }> {
    const file = written("Bilge.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(`${file}.ao`, "slides", "01a.md"), `${slide.join("\n")}\n`);
    return { file, ...(await ao("save", file)) };
  }

  it("names a size and a colour typed on a pieces block's placeholder line of a new slide", async () => {
    const { file, exit, text } = await made(['# slide · layout "Title and Content"', "title: Bilge work", ...BLOCK]);
    expect({ exit, slides: readdirSync(join(`${file}.ao`, "slides")).length }).toEqual({ exit: 0, slides: 2 });
    expect(text).toContain(`Read otherwise than typed:\n- slides/01a.md line 3: ${NOTE}\n`);
    // The size goes on a piece's own line, as the note says.
    edit(file, 2, /rounded rectangle/u, (l) => l.replace(/ · text \S+ pt/u, " · text 16–16 pt"));
    expect((await ao("save", file)).exit).toBe(0);
    edit(file, 2, /rounded rectangle/u, (l) => {
      expect(l).toContain(" · text 16 pt");
      return l;
    });
  });

  it("names them on a slide that stands", async () => {
    const { file } = await made(['# slide · layout "Title and Content"', "title: Bilge work"]);
    pieceAdded(file, 2, BLOCK.join("\n"));
    const at = slidePath(file, 2);
    const { exit, text } = await ao("save", file);
    expect(exit, text).toBe(0);
    expect(text).toMatch(new RegExp(`- slides/${at.split("/").at(-1) ?? ""} line \\d+: `, "u"));
    expect(text).toContain(NOTE);
  });
});
