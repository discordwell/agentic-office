// How a piece's words are set and coloured is on its line, typed or taken off there, and nothing else of the piece
// changes with it.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { effectiveRun, type PieceModel, readDeck } from "@agentic-office/service/core/pml";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck, partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { chartOpened, step } from "./testing/flow-chart.ts";
import { boxOf, contentOf, deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

describe("their colour alone", () => {
  const colourIn = (xml: string): string =>
    /<a:noFill\/>/u.test(xml) ? "none" : (/<a:solidFill><a:\w+ val="(\w+)"/u.exec(xml)?.[1] ?? "");

  const slideXml = (file: string, n: number): string => deckPart(file, `/ppt/slides/slide${n}.xml`);

  /** The fill of the shape that holds `words` on slide n, and its words' colour. */
  function lookOf(file: string, n: number, words: string): string {
    const sp = slideXml(file, n).split("<p:sp>").find((s) => s.includes(`<a:t>${words}</a:t>`)) ?? "";
    const own = /<p:spPr\b[^>]*>[^]*?<\/p:spPr>/u.exec(sp)?.[0].replace(/<a:ln\b[^]*?<\/a:ln>/u, "") ?? "";
    return `${colourIn(own)} ${colourIn(/<a:rPr\b[^>]*>[^]*?<\/a:rPr>/u.exec(sp)?.[0] ?? "")}`.trim();
  }

  /** Each cell of slide 1's table: its words, its fill and its words' colour. */
  const cellsOf = (file: string): string[] =>
    [...slideXml(file, 1).matchAll(/<a:tc>[^]*?<\/a:tc>/gu)].map(([tc]) =>
      [
        /<a:t>([^<]*)/u.exec(tc)?.[1] ?? "",
        colourIn(/<a:tcPr\b[^>]*>[^]*?<\/a:tcPr>/u.exec(tc)?.[0].replace(/<a:ln\w\b[^]*?<\/a:ln\w>/gu, "") ?? "") || "as its style",
        colourIn(/<a:rPr\b[^>]*>[^]*?<\/a:rPr>/u.exec(tc)?.[0] ?? "") || "as its style",
      ].join(" "),
    );

  async function saved(file: string): Promise<string> {
    const { exit, text } = await ao("save", file);
    expect(text).not.toMatch(/not (?:written|saved)|leave out stay/iu);
    expect(exit).toBe(0);
    return text;
  }

  it("takes the fill of a piece that stands off, and leaves its words their colour", async () => {
    const file = await chartOpened([1, 2, 3, 4, 5].map((i) => step(`Pass ${i}`, 2 * i - 1, 6)));
    pieceAdded(
      file,
      1,
      ["Card the wool", "Wet the felt", "Roll the mat"]
        .map((w, i) => `text box · x 1.00 y ${2 + i}.00 w 4.00 h 0.60 · words 7A3B12 on FBE9D7: ${w}`)
        .join("\n"),
    );
    await saved(file);
    edit(file, 1, /: Card the wool$/u, (l) => l.replace("words 7A3B12 on FBE9D7", "fill none"));
    edit(file, 1, /: Wet the felt$/u, (l) => l.replace("words 7A3B12 on FBE9D7", "words tx2 · no fill"));
    edit(file, 1, /: Roll the mat$/u, (l) => l.replace(": Roll", " · no fill: Roll"));
    await saved(file);
    const looks = ["Card the wool", "Wet the felt", "Roll the mat"].map((w) => lookOf(file, 1, w));
    expect(looks).toEqual(["none 7A3B12", "none tx2", "none 7A3B12"]);
    expect(readFileSync(slidePath(file, 1), "utf8")).not.toMatch(/ on FBE9D7|fill none/u);
  });

  const ROWS = "\n  | Wool | Kilos |\n  | Grey | 4 |";

  it("colours the words of a new table's cells, and those of one that stands", async () => {
    const file = await chartOpened([]);
    pieceAdded(file, 1, `table · x 1.00 y 2.00 w 5.00 h 0.80 · words 7A3B12 · fill FBE9D7${ROWS}`);
    expect(await saved(file)).toMatch(/line \d+: all its cells' words set to 7A3B12$/mu);
    expect(cellsOf(file)).toEqual(["Wool FBE9D7 7A3B12", "Kilos FBE9D7 7A3B12", "Grey FBE9D7 7A3B12", "4 FBE9D7 7A3B12"]);
    edit(file, 1, /\} table\b/u, (l) => `${l.replace(/ · cell (?:fills|text) [^·]*/gu, "")} · words tx2 · no fill`);
    await saved(file);
    expect(cellsOf(file)).toEqual(["Wool none tx2", "Kilos none tx2", "Grey none tx2", "4 none tx2"]);
  });

  it("colours all cells but those the line names", async () => {
    const file = await chartOpened([]);
    pieceAdded(file, 1, `table · x 1.00 y 2.00 w 5.00 h 0.80 · cell text 7A3B12, row 1 tx2${ROWS}`);
    await saved(file);
    expect(cellsOf(file).map((c) => c.split(" ").at(-1))).toEqual(["tx2", "tx2", "7A3B12", "7A3B12"]);
  });
});

describe("their side and spacing", () => {
  const deck = (): Uint8Array =>
    smallDeck("Kite notes", [
      { layout: "Title and Content", pieces: [titleOf("Spools"), contentOf(["Tails go on last", "Two spools tangle"])] },
      { layout: "Title Only", pieces: [titleOf("Knots"), boxOf("Note 2", 2, "Fly at dusk")] },
    ]);

  const TITLE = /^\{\w+\} title /u;

  const CONTENT = /^\{\w+\} content /u;

  /** The line of slide `n` that `find` matches in a copy opened anew. */
  const lineOf = async (file: string, n: number, find: RegExp): Promise<string> =>
    (await reread(file, n)).split("\n").find((l) => find.test(l)) ?? "";

  /** The first line of slide `n` that `find` matches with `to` made of it, saved, and read back in a copy opened anew. */
  async function after(n: number, find: RegExp, to: (line: string) => string, file = written("kite notes.pptx", deck())) {
    expect((await ao("open", file)).exit).toBe(0);
    edit(file, n, find, (l) => {
      expect(to(l)).not.toBe(l);
      return to(l);
    });
    const said = await ao("save", file);
    return { ...said, file, line: await lineOf(file, n, find) };
  }

  /** A fact put after the line's box. */
  const plus = (facts: string) => (l: string): string => l.replace(/( h \d+\.\d+)/u, `$1 · ${facts}`);

  const paragraphs = (file: string, n: number): string[] =>
    deckPart(file, `/ppt/slides/slide${n}.xml`).match(/<a:p>[^]*?<\/a:p>/gu) ?? [];

  describe("words set by their piece's line", () => {
    it("are centred, with their lines' spacing and the space after each paragraph", async () => {
      const { exit, text, file, line } = await after(1, CONTENT, plus("centered · line 1.2 · 6 pt after"));
      expect(text).toMatch(/words centered/u);
      expect(exit).toBe(0);
      expect(line).toContain(" · centered · line 1.2 · 6 pt after");
      const body = paragraphs(file, 1).filter((p) => /Tails|Two spools/u.test(p));
      expect(body).toHaveLength(2);
      for (const p of body) {
        expect(p).toMatch(/<a:pPr[^>]* algn="ctr"/u);
        expect(p).toContain('<a:lnSpc><a:spcPct val="120000"/></a:lnSpc>');
        expect(p).toContain('<a:spcAft><a:spcPts val="600"/></a:spcAft>');
      }
    });

    it("go back to their layout's where the facts are taken off, and say which", async () => {
      const { file } = await after(1, CONTENT, plus("centered · line 1.2 · 6 pt after"));
      const back = await after(1, CONTENT, (l) => l.replace(" · centered · line 1.2 · 6 pt after", ""), file);
      expect(back.text).toMatch(/centered taken off: "left-aligned", its layout's, holds now/u);
      expect(back.exit).toBe(0);
      expect(back.line).not.toMatch(/centered|line \d|pt after/u);
      expect(deckPart(file, "/ppt/slides/slide1.xml")).not.toMatch(/algn="ctr"|val="120000"|val="600"/u);
    });
  });

  it("a line shows how its words are set where their layout has it otherwise, and nowhere else", async () => {
    const set = partsRewritten(
      deck(),
      (d) => [d.slides[0]?.part].filter((p) => p !== undefined),
      (xml) =>
        xml.replaceAll(/<a:p>(?=<a:r>(?:(?!<\/a:p>)[^])*(?:Tails|Two spools))/gu, '<a:p><a:pPr algn="r"><a:lnSpc><a:spcPts val="1800"/></a:lnSpc></a:pPr>'),
    );
    const file = written("kite notes.pptx", set);
    expect(await lineOf(file, 1, CONTENT)).toContain(" · right-aligned · line exactly 18 pt");
    expect(await lineOf(file, 1, TITLE)).not.toMatch(/aligned|centered|line \d|pt (?:before|after)/u);
  });
});

describe("their height in the box", () => {
  async function opened(): Promise<string> {
    const file = written("Kiln.pptx", smallDeck("Kiln", [{ layout: "Title and Content", pieces: [titleOf("Firing the kiln"), contentOf(["Stack it at noon"]), boxOf("Note", 6, "Open it on the third day")] }]));
    await ao("open", file);
    return file;
  }

  /** The a:bodyPr of the shape that holds these words. */
  const bodyOf = (file: string, n: number, words: string): string => {
    const shapes = deckPart(file, `/ppt/slides/slide${n}.xml`).match(/<p:sp>.*?<\/p:sp>/gsu) ?? [];
    return /<a:bodyPr\b[^>]*>/u.exec(shapes.find((s) => s.includes(`>${words}<`)) ?? "")?.[0] ?? "";
  };

  const shownOf = (text: string, words: string): string => text.split("\n").find((l) => l.endsWith(`: ${words}`)) ?? "";

  const NEW: readonly (readonly [string, string, string])[] = [
    ["text box · x 1.00 y 2.00 w 4.00 h 1.00 · anchor bottom: Dry clay", "b", "anchored bottom"],
    ["rectangle · x 1.00 y 2.00 w 4.00 h 1.00 · vertically centered: Dry clay", "ctr", ""],
  ];

  it.each(NEW)("draws the words of %s there", async (line, anchor, shown) => {
    const file = await opened();
    pieceAdded(file, 1, line);
    writeFileSync(join(`${file}.ao`, "slides", "02.md"), `# slide · layout "Title Only"\ntitle: Drying\n${line}\n`);
    const saved = await ao("save", file);
    expect(saved.text).not.toMatch(/ot written/u);
    for (const n of [1, 2]) {
      expect(bodyOf(file, n, "Dry clay")).toContain(` anchor="${anchor}"`);
      const l = shownOf(await reread(file, n), "Dry clay");
      expect(l).toContain(" h 1.00 ");
      expect(/anchored \w+/u.exec(l)?.[0] ?? "").toBe(shown);
    }
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("moves the words of a text box and a placeholder that stand, and shows neither where it is the usual place", async () => {
    const file = await opened();
    expect(readFileSync(slidePath(file, 1), "utf8")).not.toContain("anchored");
    edit(file, 1, /: Open it on the third day$/u, (l) => l.replace(/: Open/u, " · vertical-align: middle: Open"));
    edit(file, 1, /: Stack it at noon$/u, (l) => l.replace(/: Stack/u, " · anchored bottom: Stack"));
    const saved = await ao("save", file);
    expect(saved.text).not.toMatch(/ot written/u);
    expect(bodyOf(file, 1, "Open it on the third day")).toContain(' anchor="ctr"');
    expect(bodyOf(file, 1, "Stack it at noon")).toContain(' anchor="b"');
    const slide = await reread(file, 1);
    expect(shownOf(slide, "Open it on the third day")).toContain(" · anchored middle");
    expect(shownOf(slide, "Stack it at noon")).toContain(" · anchored bottom");
    edit(file, 1, /: Open it on the third day$/u, (l) => l.replace("anchored middle", "anchored top"));
    expect((await ao("save", file)).text).not.toMatch(/ot written/u);
    expect(shownOf(await reread(file, 1), "Open it on the third day")).not.toContain("anchored");
  });
});

describe("words of two colours", () => {
  const EMU = 914400;

  const BLACK = '<a:srgbClr val="000000"/>';

  const TX2 = '<a:schemeClr val="tx2"/>';

  const para = (words: string, colour: string, size = 1600): string =>
    `<a:p><a:r><a:rPr lang="en-US" sz="${size}"><a:solidFill>${colour}</a:solidFill></a:rPr><a:t>${words}</a:t></a:r></a:p>`;

  const card = (id: number, x: number, paras: string): string =>
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="tile ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${x * EMU}" y="${4.5 * EMU}"/><a:ext cx="${2 * EMU}" cy="${1.6 * EMU}"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="lt2"/></a:solidFill></p:spPr><p:txBody><a:bodyPr anchor="t"/><a:lstStyle/>${paras}</p:txBody></p:sp>`;

  /** Slide 1 with a card of black and tx2 words, then a card of black words alone. */
  const cardsOn = (bytes: Uint8Array): Uint8Array =>
    partsRewritten(
      bytes,
      (d) => [d.slides[0]?.part].filter((p) => p !== undefined),
      (xml) =>
        xml.replace(
          "</p:spTree>",
          `${card(971, 1, para("brisk", BLACK, 1400) + para("two wicks", TX2))}${card(972, 4, para("grand", BLACK) + para("nine wicks", BLACK))}</p:spTree>`,
        ),
    );

  const WORDS = / · words [^·:]+? on \w+/u;

  it("takes a two-colour card's shown colours back unchanged, and refuses them on a one-colour card saying what it takes", async () => {
    const file = written("wick tiles.pptx", cardsOn(generatedDeck("briefing.6")));
    expect((await ao("open", file)).exit).toBe(0);
    let shown = "";
    edit(file, 1, /\} rounded rectangle · x 1\.00 /u, (l) => {
      shown = WORDS.exec(l)?.[0] ?? "";
      return l;
    });
    expect(shown).toMatch(/^ · words (?:000000, tx2|tx2, 000000) on lt2$/u);
    const ink = shown.slice(" · words ".length, -" on lt2".length);
    edit(file, 1, /\} rounded rectangle · x 4\.00 /u, (l) => l.replace(WORDS, shown));
    const saved = (await ao("save", file)).text;
    expect(saved).not.toMatch(/is no colour/u);
    expect(saved).toContain(
      `"${ink}" is the colours of words that have several, as ao shows them; a save gives a piece's words one colour: write one, as \`words ${ink.split(", ")[0] ?? ""} on lt2\``,
    );
    edit(file, 1, /\} rounded rectangle · x 4\.00 /u, (l) => l.replace(WORDS, " · words 000000 on lt2"));
    edit(file, 1, /\} two wicks$/u, (l) => l.replace("two wicks", "three wicks"));
    const again = (await ao("save", file)).text;
    expect(again).toMatch(/^Saved wick tiles\.pptx: 1 change written\.$/mu);
  });
});

describe("back to the deck's usual colours", () => {
  const BOX = "text box · x 0.90 y {y} w 11.50 h 0.80 · text 24 pt";

  /** A starter deck with a second slide of these text box lines under a title, saved. */
  async function deck(name: string, boxes: readonly string[]): Promise<string> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const lines = boxes.map((b, i) => BOX.replace("{y}", (1.9 + i).toFixed(2)) + b);
    const slide = ['# slide · layout "Title Only"', "title: Rockpool tally", ...lines].join("\n");
    writeFileSync(join(`${file}.ao`, "slides", "02-tally.md"), `${slide}\n`);
    expect((await ao("save", file)).exit).toBe(0);
    return file;
  }

  /** The piece of slide 2 that holds `words`, what its first words are drawn in, and its fill. */
  function drawn(file: string, words: string): { readonly ink: string; readonly fill: PieceModel["fill"] } {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    const d = opened.ok ? readDeck(opened.doc) : null;
    const s = d?.ok === true ? d.model.slides[1] : undefined;
    if (d?.ok !== true || s === undefined) throw new Error("the deck does not read");
    const i = s.pieces.findIndex((p) =>
      p.text?.paragraphs.some((x) => x.runs.some((r) => r.kind === "text" && r.text === words)),
    );
    const p = s.pieces[i];
    if (p === undefined) throw new Error(`no piece holds ${words}`);
    return { ink: effectiveRun(d.model, s, { piece: [i] }, 0, 0).color.rgb.toUpperCase(), fill: p.fill };
  }

  const lineOf = (file: string, words: string): string =>
    readFileSync(slidePath(file, 2), "utf8")
      .split("\n")
      .find((l) => l.endsWith(`: ${words}`)) ?? "";

  const usualOf = (file: string): string =>
    /^A text piece's words are .+$/mu.exec(readFileSync(join(`${file}.ao`, "deck.md"), "utf8"))?.[0] ?? "";

  it("sets the usual fill where the usual colours stand on each piece's own fill", async () => {
    const file = await deck("Rockpool tally three.pptx", [
      " · words FFFFFF on accent1: Limpets",
      " · words FFFFFF on accent1: Barnacles",
      " · words FFFFFF on accent1: Periwinkles",
      " · words 1C2430 on accent2: Dogwhelks",
    ]);
    expect(usualOf(file)).toBe(
      "A text piece's words are lt1 on accent1, its own fill, unless its line names other colours.",
    );
    edit(file, 2, /: Dogwhelks$/u, (l) => l.replace(/ · words \w+ on accent2/u, ""));
    const saved = await ao("save", file);
    expect(saved.text).toMatch(/: \{\w+\} words set to the usual lt1, filled with the usual accent1$/mu);
    expect(lineOf(file, "Dogwhelks")).not.toMatch(/ · words /u);
    expect(drawn(file, "Dogwhelks")).toEqual(drawn(file, "Limpets"));
  });

  it("refuses a line with two words-on facts, naming what to keep", async () => {
    const file = await deck("Rockpool tally four.pptx", [": Limpets held on the ledge."]);
    const two = " · words C0504D on FFFFFF · words 14304A on FFFFFF: Limpets";
    edit(file, 2, /: Limpets held/u, (l) => l.replace(": Limpets", two));
    const lines = readFileSync(slidePath(file, 2), "utf8");
    writeFileSync(
      slidePath(file, 2),
      `${lines.trimEnd()}\n${BOX.replace("{y}", "3.90")} · words C0504D on FFFFFF · words accent1 on FFFFFF: Wrack\n`,
    );
    const saved = await ao("save", file);
    const refused = saved.text.split("\n").filter((l) => l.includes("two `words … on …` on one line: keep one"));
    // Both lines are refused for one reason, so they are one entry.
    expect(refused).toHaveLength(1);
    expect(refused[0]).toMatch(/ lines \d+ and \d+: not written: /u);
    expect(drawn(file, "Limpets held on the ledge.").ink).toBe("1C2430");
  });
});
