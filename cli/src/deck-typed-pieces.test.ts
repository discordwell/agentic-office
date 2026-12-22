// A piece's line is read as people type it: its box, colours, kind and name in the words and the order they have for
// them.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, notesOf, pieceAdded, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { anchorAt, chartOpened, step } from "./testing/flow-chart.ts";
import { framedSquarePng } from "./testing/png.ts";
import { deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

describe("boxes and kinds", () => {
  async function opened(): Promise<string> {
    const file = written("Osier.pptx", smallDeck("Osier", [{ layout: "Title Only", pieces: [titleOf("Willow to basket")] }]));
    await ao("open", file);
    return file;
  }

  const WORDS = / text box · x 1\.00 y 2\.00 w 5\.00 h 0\.60 [^\n]*: Cut in winter/u;

  const LINES: readonly (readonly [string, RegExp])[] = [
    ["pieces · 2 columns\n  - heading: Cut\n  - heading: Soak", /Cut[^]*Soak/u],
    ["pieces · row\n  - Cut\n  - Soak\n  - Weave", / group "Pieces" · [^]*Cut[^]*Soak[^]*Weave/u],
  ];

  describe("a new piece typed as people type one", () => {
    it.each(LINES)("%s", async (line, shown) => {
      const file = await opened();
      pieceAdded(file, 1, line);
      const stands = await ao("save", file);
      expect(stands.text).not.toMatch(/not written|Not written|not saved/iu);
      expect(readFileSync(slidePath(file, 1), "utf8")).toMatch(shown);
      writeFileSync(join(`${file}.ao`, "slides", "01a.md"), `# slide · layout "Title Only"\ntitle: Weaving\n${line}\n`);
      const added = await ao("save", file);
      expect(added.text).not.toMatch(/not written|Not written|not saved/iu);
      expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(shown);
    });

    it("is a piece under the slide's notes too, and none of the words said there", async () => {
      const file = await opened();
      const path = slidePath(file, 1);
      const typed = "text box at x 1.00 y 2.00 w 5.00 h 0.60: Cut in winter\ncards\n  - heading: Soak\n    text: For a week\n| Rod | Days |\n|---|---|\n| Ash | 7 |";
      writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\nnotes: Rods on the table\n${typed}\n`);
      const { exit, text } = await ao("save", file);
      expect(exit, text).toBe(0);
      const now = readFileSync(path, "utf8");
      expect(now).toMatch(WORDS);
      expect(now).toMatch(/ group "Pieces" · [^]*Soak/u);
      expect(now).toMatch(/ table 2 × 2 · [^]*Ash \|/u);
      expect(notesOf(now)).toContain("Rods on the table");
      expect(notesOf(now)).not.toMatch(/Cut in winter|Soak|Ash/u);
    });

    it("a chart by its kind first is that chart, and its lines are no notes", async () => {
      const file = await opened();
      const path = slidePath(file, 1);
      const was = readFileSync(path, "utf8").trimEnd();
      writeFileSync(path, `${was}\nnotes: Rods on the table\nbar chart:\n  title: Rods cut\n  categories: May · June\n  series "Rods": 40 · 60\n  alt: Rods cut in May and June\n`);
      const { exit, text } = await ao("save", file);
      expect(exit, text).toBe(0);
      const now = readFileSync(path, "utf8");
      expect(now).toMatch(/ chart, [^\n]*bar/u);
      expect(notesOf(now)).not.toContain("40");
    });
  });
});

describe("lines and arrows", () => {
  /** Each connector of a slide: its preset, turns, box in inches, heads, dash, width in points and colour; and its ends' pieces. */
  const linesIn = (file: string, n: number): string[] =>
    (deckPart(file, `/ppt/slides/slide${n}.xml`).match(/<p:cxnSp>[^]*?<\/p:cxnSp>/gu) ?? []).map((x) => {
      const at = (re: RegExp): string => re.exec(x)?.[1] ?? "";
      const inch = (re: RegExp): string => (Number(at(re)) / 914_400).toFixed(2);
      const box = [/<a:off x="(-?\d+)"/u, /<a:off [^>]*y="(-?\d+)"/u, /<a:ext cx="(\d+)"/u, /<a:ext [^>]*cy="(\d+)"/u].map(inch).join(" ");
      const flags = ["flipH", "flipV", "headEnd", "tailEnd", "prstDash", "stCxn", "endCxn"].filter((f) => x.includes(f));
      const width = Number(at(/<a:ln [^>]*w="(\d+)"/u)) / 12_700;
      return [at(/prst="(\w+)"/u), box, ...flags, width, at(/<a:ln\b[^]*?val="(\w+)"/u)].join(" ");
    });

  /** The lines of a slide's file that name a connector, anchors taken off. */
  const shown = (text: string): string[] =>
    text.split("\n").map((l) => l.replace(/^\{\w+\} /u, "")).filter((l) => /^(?:line|arrow|double arrow|connector)\b/u.test(l));

  it("draws a deck's first line, arrow and joined arrow 2 points wide, in the accent or in the ink where that does not show", async () => {
    const file = await chartOpened([]);
    const body = [
      "rectangle · x 1.00 y 2.00 w 2.00 h 0.80: Card the wool",
      "rectangle · x 5.00 y 2.00 w 2.00 h 0.80: Wet the felt",
      "arrow from Card the wool to Wet the felt",
      "line · x 1.00 y 4.00 w 6.00 h 0.00",
      "arrow · x 1.00 y 5.00 w 3.00 h 0.00",
      "line · x 1.00 y 6.00 w 6.00 h 0.00 · outline 0.5 pt 808080",
    ].join("\n");
    for (const [name, ground] of [["02a", ""], ["02b", " · background 0C2340"]] as const)
      writeFileSync(join(`${file}.ao`, "slides", `${name}.md`), `# slide · layout "Title Only"${ground}\ntitle: How felt is made\n${body}\n`);
    const { exit, text } = await ao("save", file);
    expect(text).not.toMatch(/not written/iu);
    expect(exit).toBe(0);
    const looks = [2, 3].map((n) =>
      (deckPart(file, `/ppt/slides/slide${n}.xml`).match(/<p:cxnSp>[^]*?<\/p:cxnSp>/gu) ?? []).map((x) =>
        [/<a:ln [^>]*w="(\d+)"/u, /<a:(tailEnd) type="triangle"/u, /<a:ln(?:Ref)? [^]*?<a:s(?:chemeClr|rgbClr) val="(\w+)"/u].map((re) => re.exec(x)?.[1] ?? "").filter((v) => v !== "").join(" "),
      ),
    );
    const drawn = (colour: string): string[] => [`25400 ${colour}`, `25400 tailEnd ${colour}`, "6350 808080", `25400 tailEnd ${colour}`];
    expect(looks.map((l) => l.toSorted())).toEqual([drawn("accent1").toSorted(), drawn("bg1").toSorted()]);
  });

  it("turns one that stands, moves it and gives it a head, from its own line", async () => {
    const file = await chartOpened([]);
    pieceAdded(file, 1, "line · x 1.00 y 2.00 w 3.00 h 1.00 · outline 1 pt 404040");
    expect((await ao("save", file)).exit).toBe(0);
    edit(file, 1, /\} line · /u, (l) => l.replace("line · x 1.00 y 2.00", "arrow · x 2.00 y 4.00").replace(" · outline", " · points down and left · outline"));
    const { exit, text } = await ao("save", file);
    expect(text).not.toMatch(/not written/iu);
    expect(exit).toBe(0);
    expect(linesIn(file, 1)).toEqual(["line 2.00 4.00 3.00 1.00 flipH tailEnd 1 404040"]);
    expect(shown(await reread(file, 1))).toEqual(["arrow · x 2.00 y 4.00 w 3.00 h 1.00 · points down and left · outline 1 pt 404040"]);
    edit(file, 1, /\} arrow · /u, (l) => l.replace(" · points down and left", ""));
    expect((await ao("save", file)).exit).toBe(0);
    expect(linesIn(file, 1)).toEqual(["line 2.00 4.00 3.00 1.00 tailEnd 1 404040"]);
  });

  it("joins the two boxes a line typed by its box runs between, so that it goes where they go", async () => {
    const file = await chartOpened([step("Card the wool", 1, 2), step("Wet the felt", 5, 2), step("Roll the mat", 5, 5)]);
    pieceAdded(
      file,
      1,
      [
        "arrow · x 2.65 y 2.42 w 2.30 h 0.00 · outline 1 pt 404040",
        "line · x 5.80 y 2.80 w 0.00 h 2.20 · outline 1 pt 404040",
        "arrow · x 1.80 y 2.80 w 0.00 h 1.50 · outline 1 pt 404040",
      ].join("\n"),
    );
    const { exit, text } = await ao("save", file);
    expect(text).not.toMatch(/not written/iu);
    expect(exit).toBe(0);
    const [card, wet, roll] = [/: Card the wool/u, /: Wet the felt/u, /: Roll the mat/u].map((l) => anchorAt(file, l));
    expect(shown(await reread(file, 1))).toEqual([
      `arrow from ${card} right to ${wet} left · x 2.60 y 2.40 w 2.40 h 0.00 · outline 1 pt 404040`,
      `line from ${wet} bottom to ${roll} top · x 5.80 y 2.80 w 0.00 h 2.20 · outline 1 pt 404040`,
      "arrow · x 1.80 y 2.80 w 0.00 h 1.50 · outline 1 pt 404040",
    ]);
  });
});

describe("by people's own words", () => {
  async function opened(): Promise<string> {
    const file = written("Osier.pptx", smallDeck("Osier", [{ layout: "Title Only", pieces: [titleOf("Willow to basket")] }]));
    writeFileSync(join(dirname(file), "osier bed.png"), framedSquarePng(80, 20, 60));
    await ao("open", file);
    return file;
  }

  const NAMED = / picture "osier bed\.png" · x 1\.00 y 2\.00 [^{]* {2}alt: The osier bed/u;

  const CROPPED = / picture "osier bed\.png" · x 1\.00 y 2\.00 w 2\.00 h 3\.00 · crop left [^{]* {2}alt: The osier bed/u;

  const LINES: readonly (readonly [string, RegExp])[] = [
    ["![The osier bed](osier bed.png) · x 1.00 y 2.00 w 2.00 h 2.00", / picture "[^"]*" · x 1\.00 [^{]* {2}alt: The osier bed/u],
    ["picture · osier bed.png · x 1.00 y 2.00 w 2.00 h 3.00 · crop to fill\n  alt: The osier bed", CROPPED],
    ['photo: "osier bed.png" · crop to fill · x 1.00 y 2.00 w 2.00 h 3.00: The osier bed', CROPPED],
    ['picture "osier bed.png" · x 1.00 y 2.00 w 2.00 h 2.00\n  alt: The osier bed', NAMED],
    ['rect "Panel" · x 1.00 y 2.00 w 4.00 h 1.00 · fill accent2: Soak', / rectangle · x 1\.00 y 2\.00 w 4\.00 h 1\.00 [^\n]*accent2[^\n]*: Soak/u],
    ['icon "leaf" · x 1.00 y 2.00 w 1.00 h 1.00 · accent2', / group "leaf" · x 1\.\d\d y 2\.\d\d /u],
    ['<svg viewBox="0 0 144 72" width="144" height="72">\n<rect x="0" y="0" width="60" height="60" fill="accent1"/>\n<circle cx="110" cy="30" r="30" fill="accent2"/>\n</svg>', / oval · x /u],
    ['group "Steps" · x 1.00 y 2.00 w 4.00 h 1.00\n  oval · x 1.00 y 2.00 w 1.00 h 1.00: 1\n  text box · x 2.20 y 2.20 w 2.80 h 0.50: Cut in winter', / oval · x 1\.00 [^\n]*: 1\n[^{]*(?:\{[^{]*)?\{\w+\} text box · x 2\.20 [^\n]*: Cut in winter/u],
  ];

  it.each(LINES)("takes %s", async (line, shown) => {
    const file = await opened();
    pieceAdded(file, 1, line);
    const stands = await ao("save", file);
    expect(stands.text).not.toMatch(/not written|Not written/u);
    expect(readFileSync(slidePath(file, 1), "utf8")).toMatch(shown);
    writeFileSync(join(`${file}.ao`, "slides", "02.md"), `# slide · layout "Title Only"\ntitle: Weaving\n${line}\n`);
    const added = await ao("save", file);
    expect(added.text).not.toMatch(/not written|Not written/u);
    expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(shown);
  });

  it("takes a picture's facts after its file's name in another picture's place, and on a slide's background", async () => {
    const file = await opened();
    writeFileSync(join(dirname(file), "peeled rods.png"), framedSquarePng(80, 10, 70));
    pieceAdded(file, 1, "picture · x 1.00 y 2.00 w 2.00 h 2.00: osier bed.png\n  alt: The osier bed");
    await ao("save", file);
    const path = slidePath(file, 1);
    writeFileSync(path, readFileSync(path, "utf8").replace(/^(#.*)$/mu, "$1 · background osier bed.png · crop to fill").replace(/(picture "osier bed\.png" · x 1\.00 y 2\.00 w 2\.00) h 2\.00.*$/mu, "$1 h 3.00: peeled rods.png · crop to fill"));
    const saved = await ao("save", file);
    expect(saved.text).not.toMatch(/ot written/u);
    const slide = readFileSync(slidePath(file, 1), "utf8");
    expect(slide).toMatch(/^# .* · background picture image\d\.png$/mu);
    expect(slide).toMatch(/ picture "peeled rods\.png" · x 1\.00 y 2\.00 w 2\.00 h 3\.00 · crop left /u);
  });

  it("leaves words of a list alone that start with such a name and give no box", async () => {
    const file = await opened();
    writeFileSync(join(`${file}.ao`, "slides", "02.md"), '# slide · layout "Title and Content"\ntitle: Weaving\ncontent:\nPhoto: the osier bed in May\nBox: sent on Monday\n');
    expect((await ao("save", file)).exit).toBe(0);
    const slide = readFileSync(slidePath(file, 2), "utf8");
    expect(slide).toContain("Photo: the osier bed in May");
    expect(slide).toContain("Box: sent on Monday");
  });

  const CAULDRON = "rectangle · x 1.00 y 2.00 w 2.50 h 1.00: Soak in\nrectangle · x 5.00 y 2.00 w 2.50 h 1.00: Strip to white\nrectangle · x 9.00 y 2.00 w 2.50 h 1.00: Weave";

  it("glues an arrow to the pieces its line names by their words with no quotes round them", async () => {
    const file = await opened();
    writeFileSync(join(`${file}.ao`, "slides", "02.md"), `# slide · layout "Title Only"\ntitle: Weaving\n${CAULDRON}\narrow from Soak in to Strip to white: Yes\nline from Strip to white right to Weave left · dashed\n`);
    const saved = await ao("save", file);
    expect(saved.text).not.toMatch(/ot written/u);
    const slide = readFileSync(slidePath(file, 2), "utf8");
    const [soak, strip, weave] = ["Soak in", "Strip to white", "Weave"].map((w) => new RegExp(`(\\{\\w+\\}) rectangle [^\\n]*: ${w}$`, "mu").exec(slide)?.[1]);
    expect(slide).toContain(` arrow from ${soak} right to ${strip} left `);
    expect(slide).toMatch(/ line from [^\n]* · dashed/u);
    expect(slide).toContain(` line from ${strip} right to ${weave} left `);
  });

  it("says which name of an arrow's line no piece holds", async () => {
    const file = await opened();
    pieceAdded(file, 1, `${CAULDRON}\narrow from Soak in to Wave`);
    expect((await ao("save", file)).text).toMatch(/no piece of this slide holds the words "Wave"/u);
  });
});

describe("in people's own words", () => {
  async function opened(): Promise<string> {
    const file = written("Heddle.pptx", smallDeck("Heddle", [{ layout: "Title Only", pieces: [titleOf("Warp and weft")] }]));
    await ao("open", file);
    return file;
  }

  const FACTS: readonly (readonly [string, RegExp])[] = [
    ["size 20 pt", /<a:rPr\b[^>]*\bsz="2000"/u],
    ["font size: 20", /<a:rPr\b[^>]*\bsz="2000"/u],
    ["20pt", /<a:rPr\b[^>]*\bsz="2000"/u],
    ["align right", /<a:pPr\b[^>]*\balgn="r"/u],
    ["right aligned", /<a:pPr\b[^>]*\balgn="r"/u],
    ["color navy", /<a:rPr\b[^>]*>\s*<a:solidFill><a:srgbClr val="000080"\/>/u],
    ["text colour: accent2", /<a:rPr\b[^>]*>\s*<a:solidFill><a:schemeClr val="accent2"\/>/u],
    ["background #F4F1EA", /<p:spPr>(?:(?!<\/p:spPr>).)*<a:solidFill><a:srgbClr val="F4F1EA"\/>/su],
    ["border 2px 1F3A5F", /<a:ln w="19050"[^>]*><a:solidFill><a:srgbClr val="1F3A5F"\/>/u],
  ];

  const LINE = "x 1.00 y 2.00 w 4.00 h 0.80";

  it.each(["text box", "rectangle"].flatMap((piece) => FACTS.map(([fact, xml]) => [piece, fact, xml] as const)))(
    "a new %s takes %s",
    async (piece, fact, xml) => {
      const file = await opened();
      pieceAdded(file, 1, `${piece} · ${LINE} · ${fact}: Throw the shuttle`);
      expect((await ao("save", file)).text).not.toMatch(/not written|Not written/u);
      expect(deckPart(file, "ppt/slides/slide1.xml").split("<p:sp>").at(-1)).toMatch(xml);
    },
  );
});
