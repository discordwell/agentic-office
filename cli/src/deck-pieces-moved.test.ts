// A piece whose lines are cut from one slide's file and put on another's is moved there whole, and stays where it was
// if the save cannot put it there.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

/** A picture of one blue dot. */
const DOT = Buffer.from(
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPj/HwADBwIAMCbHYQAAAABJRU5ErkJggg==",
  "base64",
);

const PIECES = {
  cards: ["pieces · row · join arrow · x 0.60 y 1.85 w 12.00 h 1.80", "  - heading: Sow", "    text: Two rows", "  - heading: Weed", "    text: Hoe in May"],
  table: ["table · x 0.60 y 1.85 w 6.00 h 1.20", "  | Row | Leeks |", "  | Hedge | 41 |", "  | Wall | 36 |"],
  "text box": ["text box · x 0.60 y 1.85 w 6.00 h 0.80 · text 20 pt: Hedge by the wall"],
  picture: ["picture · x 9.00 y 1.85 w 2.00 h 2.00: dot.png", "  alt: A blue dot"],
};

const slideXml = (file: string, n: number): string => deckPart(file, `/ppt/slides/slide${n}.xml`);

describe("to a slide that stands", () => {
  /** A deck whose slide 2 holds the piece, slide 3 a title alone. */
  async function plots(piece: keyof typeof PIECES): Promise<string> {
    const file = written("Plots.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(`${file}.ao`, "..", "dot.png"), DOT);
    const slides = { "01a.md": ["title: Leek rows", ...PIECES[piece]], "01b.md": ["title: Bean rows"] };
    for (const [f, lines] of Object.entries(slides))
      writeFileSync(join(`${file}.ao`, "slides", f), `${['# slide · layout "Title Only"', ...lines].join("\n")}\n`);
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    return file;
  }

  /** Slide 2's piece cut from its file, `as` its lines are to read, put on slide 3's before its notes. */
  function moved(file: string, as: (line: string) => string): void {
    const [from, to] = [slidePath(file, 2), slidePath(file, 3)];
    const all = readFileSync(from, "utf8").split("\n");
    const at = all.findIndex((l) => /^\{\w+\} (?:group|table|text box|picture)\b/u.test(l));
    const end = all.findIndex((l, i) => i > at && !l.startsWith("  "));
    writeFileSync(from, [...all.slice(0, at), ...all.slice(end)].join("\n"));
    const lines = all.slice(at, end).filter((l) => !/^\s*⚑/u.test(l)).map(as);
    writeFileSync(to, readFileSync(to, "utf8").replace(/^notes \{/mu, () => `${lines.join("\n")}\nnotes {`));
  }

  it("writes what the moved lines change", async () => {
    const file = await plots("cards");
    moved(file, (l) => l.replace("Hoe in May", "Hoe in June"));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(slideXml(file, 3)).toContain("Hoe in June");
    expect(slideXml(file, 2)).not.toContain("Hoe in");
  });

  it("leaves it on its slide where its line there is not written", async () => {
    const file = await plots("text box");
    const was = slideXml(file, 2);
    moved(file, (l) => l.replace(/ x [\d.]+/u, " x 99999.00"));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(1);
    expect(slideXml(file, 2)).toBe(was);
    expect(slideXml(file, 3)).not.toContain("Hedge by the wall");
  });
});

describe("to a slide the save adds", () => {
  const NOTE = "text box · x 0.60 y 5.60 w 6.00 h 0.50: Count them in spring";

  /** A deck whose slide 2 holds the pieces and a note. */
  async function plots(...pieces: (keyof typeof PIECES)[]): Promise<string> {
    const file = written("Plots.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(`${file}.ao`, "..", "dot.png"), DOT);
    const lines = ['# slide · layout "Title Only"', "title: Leek rows", ...pieces.flatMap((k) => PIECES[k]), NOTE];
    writeFileSync(join(`${file}.ao`, "slides", "01a.md"), `${lines.join("\n")}\n`);
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    return file;
  }

  const HEAD = /^\{\w+\} (?:group|table|text box|picture)\b/u;

  /** The lines of slide 2's piece at `n` among its pieces, taken out of its file, `as` they are to read. */
  function cut(file: string, as: (line: string) => string, n = 0): string[] {
    const from = slidePath(file, 2);
    const all = readFileSync(from, "utf8").split("\n");
    const at = all.flatMap((l, i) => (HEAD.test(l) ? [i] : []))[n] ?? -1;
    const end = all.findIndex((l, i) => i > at && !l.startsWith("  "));
    writeFileSync(from, [...all.slice(0, at), ...all.slice(end)].join("\n"));
    return all.slice(at, end).filter((l) => !/^\s*⚑/u.test(l)).map(as);
  }

  const newSlide = (file: string, name: string, title: string, lines: readonly string[], layout = "Title Only"): void =>
    writeFileSync(join(`${file}.ao`, "slides", name), `${[`# slide · layout "${layout}"`, `title: ${title}`, ...lines].join("\n")}\n`);

  /** The slide's pieces but its placeholders: each one's XML without its ids and its slide's relationships. */
  const drawn = (xml: string): string[] =>
    [...xml.matchAll(/<p:(sp|pic|graphicFrame|cxnSp)>.*?<\/p:\1>/gsu)]
      .map((m) => m[0])
      .filter((x) => !x.includes("<p:ph "))
      .map((x) => x.replace(/ (?:id|idx|r:embed|val)="[^"]*"/gu, "").replace(/<(p:nv\w+Pr|a:ext uri)>?.*?<\/(?:p:nv\w+Pr|a:ext)>/gsu, ""));

  const kept = (l: string): string => l;

  const bare = (l: string): string => l.replace(/\{\w+\} ?/gu, "");

  describe.each([
    ["with their anchors", kept],
    ["without their anchors", bare],
  ] as const)("a piece's lines cut and put on a new slide's file %s", (_, as) => {
    it.each(["table", "picture"] as const)("move it there in one save: %s", async (kind) => {
      const file = await plots(kind);
      const was = drawn(slideXml(file, 2));
      newSlide(file, "02a.md", "More leeks", cut(file, as));
      const s = await ao("save", file);
      expect(s.exit, s.text).toBe(0);
      expect(s.text).not.toContain("Not written");
      expect(drawn(slideXml(file, 3))).toEqual(was.slice(0, -1));
      expect(drawn(slideXml(file, 2))).toEqual(was.slice(-1));
      expect((await ao("save", file)).text).toMatch(/^Nothing to/u);
    });
  });

  it("keeps it on a slide written anew in its own file", async () => {
    const file = await plots("cards");
    const lines = cut(file, kept);
    const own = slidePath(file, 2).split("/").at(-1) ?? "";
    newSlide(file, own, "Work", lines);
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(slideXml(file, 2)).toContain("Hoe in May");
    expect(slideXml(file, 2)).toContain("Work");
  });

  it("leaves it on its slide, its line back, where the new slide is not added", async () => {
    const file = await plots("cards");
    const was = slideXml(file, 2);
    newSlide(file, "02a.md", "More leeks", cut(file, kept), "Leeks and beans");
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(1);
    expect(slideXml(file, 2)).toBe(was);
    expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(/^\{\w+\} group "Pieces"/mu);
  });

  it("keeps a copy's colours where the new slide's own shapes change which colours are the deck's usual ones", async () => {
    const file = await plots("cards");
    const [own, was] = [readFileSync(slidePath(file, 2), "utf8"), drawn(slideXml(file, 2))];
    const cards = cut(file, kept);
    writeFileSync(slidePath(file, 2), own);
    const row = [0, 1, 2, 3, 4, 5, 6, 7].map((k) => `rectangle · x ${(0.6 + 1.5 * k).toFixed(2)} y 5.00 w 1.40 h 0.80 · fill accent1 · words bg1 · text 16 pt: Row ${k + 1}`);
    newSlide(file, "02a.md", "More leeks", [...cards, ...row]);
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(s.text).not.toContain("the usual");
    expect(drawn(slideXml(file, 3)).filter((x) => /Sow|Weed/u.test(x))).toEqual(was.filter((x) => /Sow|Weed/u.test(x)));
  });
});

describe("as its own slide is deleted", () => {
  /** The name of the layout whose theme.md line lists these placeholders. */
  function layoutWith(file: string, places: string): string {
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    return new RegExp(`^- "([^"]+)": ${places} · `, "mu").exec(theme)?.[1] ?? "";
  }

  /** A deck of a cover, a slide of bullets, and a slide that holds a table and a text box. */
  async function deck(): Promise<string> {
    const file = written("Grog.pptx", new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const layout = layoutWith(file, "title, content");
    const slides = join(`${file}.ao`, "slides");
    writeFileSync(
      join(slides, "01a.md"),
      [
        `# slide · layout "${layout}"`,
        "title: Grog tally",
        "content:",
        "  - Nub count rises",
        "  - Lug count holds",
        "",
      ].join("\n"),
    );
    writeFileSync(
      join(slides, "01b.md"),
      [
        `# slide · layout "${layout}"`,
        "title: Frit tally",
        "table · x 0.60 y 1.85 w 8.00 h 1.20",
        "  | Hopper | Quern |",
        "  | Sagger | 4 |",
        "  | Bisque | 1 |",
        "text box · x 0.60 y 5.60 w 6.00 h 0.80: Spout check due",
        "",
      ].join("\n"),
    );
    expect((await ao("save", file)).exit).toBe(0);
    return file;
  }

  /** The lines of a piece's block in slide n's file: the line `find` matches and every indented line under it. */
  function cut(file: string, n: number, find: RegExp): { lines: string[]; anchor: string } {
    const path = slidePath(file, n);
    const all = readFileSync(path, "utf8").split("\n");
    const at = all.findIndex((l) => find.test(l));
    let end = at + 1;
    while (end < all.length && (all[end] ?? "").startsWith("  ")) end++;
    writeFileSync(path, [...all.slice(0, at), ...all.slice(end)].join("\n"));
    return { lines: all.slice(at, end), anchor: /^\{([a-z0-9]+)\}/u.exec(all[at] ?? "")?.[1] ?? "" };
  }

  /** `lines` written into slide n's file before its notes. */
  function pasted(file: string, n: number, lines: readonly string[]): void {
    const path = slidePath(file, n);
    const all = readFileSync(path, "utf8").split("\n");
    const notes = all.findIndex((l) => l.startsWith("notes {"));
    writeFileSync(path, [...all.slice(0, notes), ...lines, ...all.slice(notes)].join("\n"));
  }

  /** The deck's slides as deck.md counts them after the save. */
  const slideCount = (file: string): number =>
    Number(/^(\d+) slides? /mu.exec(readFileSync(join(`${file}.ao`, "deck.md"), "utf8"))?.[1] ?? 0);

  describe("a piece's lines written on another slide's file", () => {
    it("moves another slide's chart and picture, adds no second number, and deletes the slide", async () => {
      const file = await deck();
      const slides = join(`${file}.ao`, "slides");
      writeFileSync(join(`${file}.ao`, "..", "dot.png"), DOT);
      writeFileSync(
        join(slides, "03a.md"),
        [
          `# slide · layout "${layoutWith(file, "title")}"`,
          "title: Tessel tally",
          "chart column · x 0.60 y 1.85 w 6.00 h 3.00",
          "  categories: Nub · Lug",
          '  series "Hopper": 3 · 5',
          "  alt: Nub and Lug",
          "picture · x 7.00 y 1.85 w 2.00 h 2.00: dot.png",
          "  alt: Hopper",
          "",
        ].join("\n"),
      );
      expect((await ao("save", file)).exit).toBe(0);
      for (const find of [/ chart, /u, / picture "/u, / slide number · /u]) pasted(file, 2, cut(file, 4, find).lines);
      rmSync(slidePath(file, 4));
      const s = await ao("save", file);
      expect(s.text).toMatch(/: a chart added at x 0\.60 y 1\.85 w 6\.00 h 3\.00, a copy of \{[a-z0-9]+\} of slide 4$/mu);
      expect(s.text).toMatch(/: a picture added at x 7\.00 y 1\.85 w 2\.00 h 2\.00, a copy of \{[a-z0-9]+\} of slide 4$/mu);
      expect(s.text).toMatch(/: the slide shows its own slide number, \{\w+\}: this line adds no second one$/mu);
      expect(slideCount(file)).toBe(3);
    });
  });
});

describe("two sides made one", () => {
  it("puts the words of two sides in the one place of a new layout in one save", async () => {
    const file = written("Plots.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const lines = ['# slide · layout "Two Content"', "title: Side by side", "left:", "  • Leeks", "  • Kale", "right:", "  • Beans", "  • Peas"];
    writeFileSync(join(`${file}.ao`, "slides", "01a.md"), `${lines.join("\n")}\n`);
    expect((await ao("save", file)).exit).toBe(0);
    const path = slidePath(file, 2);
    const text = readFileSync(path, "utf8");
    writeFileSync(path, text.replace('layout "Two Content"', 'layout "Title and Content"').replace(/\} left /u, "} content ").replace(/^\{\w+\} right .*\n/mu, ""));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(s.text).toMatch(/: \{\w+\} right deleted$/mu);
    const xml = deckPart(file, "/ppt/slides/slide2.xml");
    expect([...xml.matchAll(/<a:t>([^<]*)/gu)].map((m) => m[1])).toEqual(expect.arrayContaining(["Leeks", "Kale", "Beans", "Peas"]));
    expect(readFileSync(slidePath(file, 2), "utf8")).not.toMatch(/\} right /u);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });
});
