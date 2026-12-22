// A piece's lines typed a second time, on its slide or another, make a copy that looks like it, with the words the
// lines give.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import { withPart } from "./testing/book-part.ts";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const EMU = 914_400;

describe("groups, tables and pictures", () => {
  /** A picture of one blue dot. */
  const DOT = Buffer.from(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPj/HwADBwIAMCbHYQAAAABJRU5ErkJggg==",
    "base64",
  );

  /** A deck whose slide 2 holds three joined cards, slide 3 a table in its content's place and a picture, slide 4 a title. */
  async function leeks(name: string): Promise<string> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    writeFileSync(join(`${file}.ao`, "..", "dot.png"), DOT);
    const slides = {
      "01a.md": [
        '# slide · layout "Title Only"',
        "title: Leek rows",
        "pieces · row · join arrow · x 0.60 y 1.85 w 12.00 h 1.80",
        "  - heading: Sow",
        "    text: Two rows by the hedge",
        "  - heading: Weed",
        "    text: Hoe between the rows",
        "  - heading: Lift",
        "    text: Before the frost",
      ],
      "01b.md": [
        '# slide · layout "Title and Content"',
        "title: Leeks by row",
        "content: table",
        "  | Row | Leeks |",
        "  | Hedge | 41 |",
        "  | Wall | 36 |",
        "picture · x 11.00 y 0.50 w 1.00 h 1.00: dot.png",
        "  alt: A blue dot",
      ],
      "01c.md": ['# slide · layout "Title Only"', "title: Bean rows"],
    };
    for (const [f, lines] of Object.entries(slides))
      writeFileSync(join(`${file}.ao`, "slides", f), `${lines.join("\n")}\n`);
    expect((await ao("save", file)).exit).toBe(0);
    return file;
  }

  /** The lines of the piece `find` heads on slide n, moved out to the left edge, without the ⚑ lines. */
  function linesOf(file: string, n: number, find: RegExp): string[] {
    const all = readFileSync(slidePath(file, n), "utf8").split("\n");
    const at = all.findIndex((l) => find.test(l));
    const depth = (l = ""): number => /^ */u.exec(l)?.[0].length ?? 0;
    let end = at + 1;
    while (all[end] !== "" && depth(all[end]) > depth(all[at])) end++;
    return all.slice(at, end).map((l) => l.slice(depth(all[at]))).filter((l) => !/^\s*⚑/u.test(l));
  }

  /** `lines` written on slide n's file before its notes. */
  function pasted(file: string, n: number, lines: readonly string[]): void {
    const path = slidePath(file, n);
    writeFileSync(path, readFileSync(path, "utf8").replace(/^notes \{/mu, () => `${lines.join("\n")}\nnotes {`));
  }

  const bare = (lines: readonly string[]): string[] => lines.map((l) => l.replace(/\{[a-z0-9]+\} /gu, ""));

  const slideXml = (file: string, n: number): string => deckPart(file, `/ppt/slides/slide${n}.xml`);

  const all = (xml: string, re: RegExp): string[] => [...xml.matchAll(re)].map((m) => m[1] ?? m[0]);

  /** The words of a slide's pieces, but its number's. */
  const wordsIn = (xml: string): string[] =>
    all(xml.replace(/<a:fld .*?<\/a:fld>/gsu, ""), /<a:t>([^<]*)<\/a:t>/gu);

  /** Each shape's fill, outline and form, but where it stands. */
  const looks = (xml: string): string[] =>
    all(xml, /<p:spPr>.*?<\/p:spPr>/gsu).map((x) => x.replace(/<a:xfrm.*?<\/a:xfrm>/su, ""));

  const FORMS = [
    ["with their anchors", (l: readonly string[]) => [...l]],
    ["without their anchors", bare],
  ] as const;

  describe.each(FORMS)("a piece's lines on another slide %s", (_, as) => {
    it("copy a group with its look, and write the words they change", async () => {
      const file = await leeks("Leek group.pptx");
      const own = slideXml(file, 2);
      pasted(
        file,
        4,
        as(linesOf(file, 2, /group "/u)).map((l) =>
          l.replace("y 1.85 w 12.00", "y 4.00 w 12.00").replace("Hoe between the rows", "Hoe the beans"),
        ),
      );
      const s = await ao("save", file);
      expect(s.text).toMatch(/: a group added at x 0\.60 y 4\.00 w 12\.00 h \d\.\d\d, a copy of \{[a-z0-9]+\} of slide 2$/mu);
      expect(s.text).toMatch(/: "Hoe between the rows" → "Hoe the beans"$/mu);
      expect(s.exit).toBe(0);
      const now = slideXml(file, 4);
      expect(looks(now).slice(-looks(own).length)).toEqual(looks(own));
      expect(wordsIn(now)).toEqual(["Bean rows", "Sow", "Two rows by the hedge", "Weed", "Hoe the beans", "Lift", "Before the frost"]);
      const ids = all(now, /<p:cNvPr id="(\d+)"/gu);
      expect(new Set(ids).size).toBe(ids.length);
      expect(slideXml(file, 2)).toBe(own);
      expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    });

    it("copy a table in its style, a cell reworded and a row added", async () => {
      const file = await leeks("Leek table.pptx");
      const table = as(linesOf(file, 3, /table 3 × 2/u)).map((l) => l.replace("Wall", "Ditch"));
      const alt = table.findIndex((l) => /^ {2}alt:/u.test(l));
      table.splice(alt < 0 ? table.length : alt, 0, "  | Gate | 12 |");
      pasted(file, 4, table);
      const s = await ao("save", file);
      expect(s.exit).toBe(0);
      const [own, now] = [slideXml(file, 3), slideXml(file, 4)];
      expect(wordsIn(now)).toEqual(["Bean rows", "Row", "Leeks", "Hedge", "41", "Ditch", "36", "Gate", "12"]);
      expect(all(now, /<a:tableStyleId>([^<]*)</gu)).toEqual(all(own, /<a:tableStyleId>([^<]*)</gu));
      // The table stood in its slide's content placeholder, which this slide has none of.
      expect(/<p:graphicFrame>.*?<\/p:nvGraphicFramePr>/su.exec(now)?.[0]).not.toContain("<p:ph");
      expect(wordsIn(own)).toContain("Wall");
      expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    });
  });

  it("joins the copies of the boxes a copied group's line joins, and nothing for a box not copied", async () => {
    const crate = (name: string, x: number): GPiece => ({
      kind: "shape",
      name,
      geom: "roundRect",
      box: box(x, 2.3, 1.6, 0.8),
      body: { paras: [{ runs: [{ text: name, size: 14 }] }] },
    });
    const line = (name: string, x: number, from: string, to: string): GPiece => ({
      ...{ kind: "connector", name, from, to },
      box: box(x, 2.7, 1.4, 0),
    });
    const kept = [crate("Soak", 1), crate("Bind up", 4), line("Arrow A", 2.6, "Soak", "Bind up"), line("Arrow B", 5.6, "Bind up", "Stow")];
    const file = written(
      "Leek crates.pptx",
      smallDeck("Leek crates", [
        { layout: "Title Only", pieces: [titleOf("Leek crates"), { kind: "group", name: "Lean-to", box: box(1, 2.3, 6, 0.8), children: kept }, crate("Stow", 7)] },
        { layout: "Title Only", pieces: [titleOf("Bean crates")] },
      ]),
    );
    expect((await ao("open", file)).exit).toBe(0);
    const path = slidePath(file, 2);
    const group = bare(linesOf(file, 1, /group "/u)).map((l) => l.replace("y 2.30", "y 4.30"));
    writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${group.join("\n")}\n`);
    expect((await ao("save", file)).exit).toBe(0);
    const now = slideXml(file, 2);
    const id = (text: string): string | undefined =>
      all(now, /<p:sp>.*?<\/p:sp>/gsu)
        .find((x) => x.includes(`<a:t>${text}</a:t>`))
        ?.match(/<p:cNvPr id="(\d+)"/u)?.[1];
    expect(all(now, /<a:stCxn id="(\d+)"/gu)).toEqual([id("Soak"), id("Bind up")]);
    expect(all(now, /<a:endCxn id="(\d+)"/gu)).toEqual([id("Bind up")]);
  });
});

describe("text boxes and shapes", () => {
  const run = (words: string, look: string, colour: string): string =>
    `<a:r><a:rPr lang="en-US" ${look}><a:solidFill><a:srgbClr val="${colour}"/></a:solidFill></a:rPr><a:t>${words}</a:t></a:r>`;

  const box = (id: number, geom: string, y: number, fill: string): string =>
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Box ${id}"/><p:cNvSpPr${geom === "rect" ? ' txBox="1"' : ""}/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${EMU}" y="${y * EMU}"/><a:ext cx="${5 * EMU}" cy="${1.2 * EMU}"/></a:xfrm><a:prstGeom prst="${geom}"><a:avLst/></a:prstGeom>${fill}</p:spPr><p:txBody><a:bodyPr wrap="square"/><a:lstStyle/><a:p>${run("Moss", 'sz="1800" b="1"', "7A1F2B")}${run(" and fern", 'sz="1800"', "404040")}</a:p><a:p><a:pPr algn="ctr"/>${run("by the wall", 'sz="1400"', "404040")}</a:p></p:txBody></p:sp>`;

  const PALE = '<a:solidFill><a:srgbClr val="E8EEF2"/></a:solidFill>';

  const BOTH = `${box(91, "rect", 1.8, "<a:noFill/>")}${box(92, "roundRect", 3.2, PALE)}`;

  /** A deck of three slides, the second with `pieces`: a text box and a shape of two sizes and two colours each. */
  async function mosses(name: string, pieces = BOTH): Promise<string> {
    const made = written(`new ${name}`, new Uint8Array());
    rmSync(made);
    expect((await ao("new", made)).exit).toBe(0);
    for (const [f, title] of [["01a.md", "Mosses"], ["01b.md", "Ferns"]] as const)
      writeFileSync(join(`${made}.ao`, "slides", f), `# slide · layout "Title Only"\ntitle: ${title}\n`);
    expect((await ao("save", made, "--close")).exit).toBe(0);
    const file = written(
      name,
      partsRewritten(
        new Uint8Array(readFileSync(made)),
        (d) => (d.slides[1] === undefined ? [] : [d.slides[1].part]),
        (xml) => xml.replace("</p:spTree>", `${pieces}</p:spTree>`),
      ),
    );
    expect((await ao("open", file)).exit).toBe(0);
    return file;
  }

  /** The looks and words of the runs of slide n's boxes of two paragraphs. */
  const boxesOf = (file: string, n: number): string[][] =>
    [...deckPart(file, `/ppt/slides/slide${n}.xml`).matchAll(/<p:txBody>.*?<\/p:txBody>/gsu)]
      .map(([t]) => [...t.matchAll(/<a:rPr([^>]*)>.*?srgbClr val="(\w+)".*?<a:t>([^<]*)</gsu)].map(([, look = "", colour = "", words = ""]) =>
        [/sz="\d+"/u.exec(look)?.[0], / b="1"/u.test(look), colour, words].join(" "),
      ))
      .filter((runs) => runs.length > 0);

  /** The lines of the piece `find` heads on slide 2, without anchors or ⚑ lines, at `y`. */
  function typed(file: string, find: RegExp, y: string): string[] {
    const all = readFileSync(slidePath(file, 2), "utf8").split("\n");
    const at = all.findIndex((l) => find.test(l));
    const end = all.findIndex((l, i) => i > at && !l.startsWith("  "));
    return all.slice(at, end).filter((l) => !/^\s*⚑/u.test(l)).map((l) => l.replace(/\{\w+\} /u, "").replace(/ y [\d.]+/u, ` y ${y}`));
  }

  describe("a box of several looks typed again without its anchors", () => {
    it.each([
      ["a shape on another slide", / rounded rectangle · /u, 3],
    ])("is a copy of it: %s", async (_, find, n) => {
      const file = await mosses("Moss.pptx");
      const own = boxesOf(file, 2)[0] ?? [];
      expect(own).toHaveLength(3);
      const lines = typed(file, find, "5.40").map((l) => l.replace("by the wall", "by the gate"));
      expect(lines[0]).toMatch(/ words \w+, \w+(?: · | on |$)/u);
      const path = slidePath(file, n);
      writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${lines.join("\n")}\n`);
      const s = await ao("save", file);
      expect(s.exit, s.text).toBe(0);
      expect(boxesOf(file, n).at(-1)).toEqual(own.map((r) => r.replace("wall", "gate")));
      expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    });
  });

  const FADE = '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="F2E6D9"/></a:gs><a:gs pos="100000"><a:srgbClr val="D9E8F5"/></a:gs></a:gsLst><a:lin ang="5400000"/></a:gradFill>';

  /** A text box of one look of words, in the form, on the fill and with the body given. */
  const looked = (geom: string, fill: string, body: string): string =>
    `<p:sp><p:nvSpPr><p:cNvPr id="94" name="Box 94"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${EMU}" y="${2 * EMU}"/><a:ext cx="${5 * EMU}" cy="${EMU}"/></a:xfrm><a:prstGeom prst="${geom}"><a:avLst/></a:prstGeom>${fill}</p:spPr><p:txBody>${body}<a:lstStyle/><a:p>${run("Moss by the wall", 'sz="1800"', "404040")}</a:p></p:txBody></p:sp>`;

  const WRAPPED = '<a:bodyPr wrap="square"/>';

  /** Each text box of slide 2 that says `words`: its form, fill, effects and body. */
  const madeAs = (file: string, words: string): string[] =>
    [...deckPart(file, "/ppt/slides/slide2.xml").matchAll(/<p:sp>(?:(?!<\/p:sp>).)*<\/p:sp>/gsu)]
      .filter(([x]) => x.includes(words))
      .map(([x]) => `${/<a:prstGeom.*?(?=<\/p:spPr>)/su.exec(x)?.[0] ?? ""}${/<a:bodyPr.*?(?=<a:lstStyle|<a:p>)/su.exec(x)?.[0] ?? ""}`);

  /** Slide 2's text box line a second time further down, saying `gate` for `wall`, with its anchors or without. */
  async function again(file: string, anchors: boolean): Promise<{ exit: number; text: string }> {
    const path = slidePath(file, 2);
    const lines = readFileSync(path, "utf8").trimEnd().split("\n");
    const at = lines.findIndex((l) => / text box · /u.test(l));
    const line = (lines[at] ?? "").replace(/ y [\d.]+/u, " y 5.40").replace("wall", "gate");
    lines.splice(at + 1, 0, anchors ? line : line.replace(/\{\w+\} ?/gu, ""));
    writeFileSync(path, `${lines.join("\n")}\n`);
    return ao("save", file);
  }

  describe("a text box's line a second time on its own slide", () => {
    it.each([
      ["a gradient", looked("rect", FADE, WRAPPED)],
      ["two columns", looked("rect", "<a:noFill/>", '<a:bodyPr wrap="square" numCol="2" spcCol="91440"/>')],
    ])("with its anchors is a copy of it, in its look: %s", async (_, piece) => {
      const file = await mosses("Moss.pptx", piece);
      const s = await again(file, true);
      expect(s.exit, s.text).toBe(0);
      expect(madeAs(file, "Moss by the gate")).toEqual(madeAs(file, "Moss by the wall"));
      expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    });
  });
});

describe("a turned piece", () => {
  const EXT = `<a:ext cx="${3 * EMU}" cy="${EMU}"/>`;

  const xfrm = (tag: string): string => `<${tag}:xfrm rot="1800000"><a:off x="${EMU}" y="${2 * EMU}"/>${EXT}</${tag}:xfrm>`;

  const sp = (id: number, geom: string, how: string): string =>
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Box ${id}"/><p:cNvSpPr${geom === "rect" ? ' txBox="1"' : ""}/><p:nvPr/></p:nvSpPr><p:spPr>${how}<a:prstGeom prst="${geom}"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr wrap="square"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Moss by the wall</a:t></a:r></a:p></p:txBody></p:sp>`;

  /** A deck of three slides, the second with `piece`. */
  async function mosses(piece: string): Promise<string> {
    const made = written("new Moss.pptx", new Uint8Array());
    rmSync(made);
    expect((await ao("new", made)).exit).toBe(0);
    for (const [f, title] of [["01a.md", "Mosses"], ["01b.md", "Ferns"]] as const)
      writeFileSync(join(`${made}.ao`, "slides", f), `# slide · layout "Title Only"\ntitle: ${title}\n`);
    expect((await ao("save", made, "--close")).exit).toBe(0);
    const file = written(
      "Moss.pptx",
      partsRewritten(
        new Uint8Array(readFileSync(made)),
        (d) => (d.slides[1] === undefined ? [] : [d.slides[1].part]),
        (xml) => xml.replace("</p:spTree>", `${piece}</p:spTree>`),
      ),
    );
    expect((await ao("open", file)).exit).toBe(0);
    return file;
  }

  /** The turned pieces' own sizes on slide n. */
  const turned = (file: string, n: number): string[] =>
    [...deckPart(file, `/ppt/slides/slide${n}.xml`).matchAll(/<a:xfrm[^>]*rot="1800000"[^>]*>.*?(<a:ext [^>]*>)/gsu)].map((m) => m[1] ?? "");

  /** Slide 2's turned piece, its lines as `edit` leaves them, put at the end of slide n; the save. */
  async function copied(file: string, n: number, edit: (l: string) => string): Promise<{ exit: number; text: string }> {
    const lines = readFileSync(slidePath(file, 2), "utf8").trimEnd().split("\n");
    const at = lines.findIndex((l) => /^\{\w+\} (?:text box|rounded rectangle|group)/u.test(l));
    const block = lines.slice(at).filter((l) => !/^\s*⚑/u.test(l)).map((l, i) => (i === 0 ? edit(l) : l));
    const path = slidePath(file, n);
    writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${block.join("\n")}\n`);
    return ao("save", file);
  }

  const lower = (l: string): string => l.replace(/ y [\d.]+/u, " y 3.60");

  describe("a turned piece copied by its lines", () => {
    it.each([
      ["a shape", sp(94, "roundRect", xfrm("a"))],
    ])("keeps its own size and turn on both slides: %s", async (_, piece) => {
      const file = await mosses(piece);
      const across = await copied(file, 3, (l) => l);
      expect(across.exit, across.text).toBe(0);
      expect(turned(file, 3)).toEqual([EXT]);
      const beside = await copied(file, 2, lower);
      expect(beside.exit, beside.text).toBe(0);
      expect(turned(file, 2)).toEqual([EXT, EXT]);
      expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    });
  });
});

describe("lists", () => {
  const list: GPiece = {
    kind: "shape",
    name: "Card 5",
    geom: "rect",
    box: box(1, 2, 4, 1.6),
    fill: { rgb: "F2E6D9" },
    body: {
      paras: [
        { runs: [{ text: "Dig the bed" }], bullet: { char: "•" } },
        { runs: [{ text: "Rake it level" }], bullet: { char: "#" } },
        { runs: [{ text: "Sow the leeks" }] },
      ],
    },
  };

  /** Each paragraph's words of slide 1, with its list mark. */
  const marks = (file: string): string[] =>
    [...deckPart(file, "ppt/slides/slide1.xml").matchAll(/<a:p>.*?<\/a:p>/gsu)].map((m) => {
      const mark = m[0].includes("<a:buAutoNum") ? "1. " : m[0].includes("<a:buChar") ? "• " : "";
      return mark + (/<a:t>([^<]*)/u.exec(m[0])?.[1] ?? "");
    });

  it.each([
    ["a card copied with its lines", list, /\} rectangle/u, false],
  ])("%s", async (_, piece, head, bare) => {
    const plain = smallDeck("Leeks", [{ layout: "Title Only", pieces: [titleOf("Leek rows"), piece] }]);
    const numbered = withPart(plain, "ppt/slides/slide1.xml", '<a:buChar char="#"/>', '<a:buAutoNum type="arabicPeriod"/>');
    const file = written("Leeks.pptx", numbered);
    expect(marks(file)).toEqual(["Leek rows", "• Dig the bed", "1. Rake it level", "Sow the leeks"]);

    await ao("open", file);
    const path = slidePath(file, 1);
    const text = readFileSync(path, "utf8");
    const lines = text.split("\n");
    const at = lines.findIndex((l) => head.test(l));
    const end = lines.findIndex((l) => l.startsWith("notes"));
    const copy = lines.slice(at, end).map((l, i) => (i === 0 ? l.replace(/y [\d.]+/u, "y 4.50") : l).replace(bare ? /\{\w+\} /gu : "", ""));
    writeFileSync(path, [...lines.slice(0, end), ...copy, ...lines.slice(end)].join("\n"));
    const saved = await ao("save", file);
    expect(saved.exit, saved.text).toBe(0);
    const mine = ["• Dig the bed", "1. Rake it level", "Sow the leeks"];
    expect(marks(file), saved.text).toEqual(["Leek rows", ...mine, ...mine]);
  });

  it("a line of a numbered list copied with its anchor is the next of its list", async () => {
    const plain = smallDeck("Leeks", [{ layout: "Title Only", pieces: [titleOf("Leek rows"), list] }]);
    const numbered = withPart(plain, "ppt/slides/slide1.xml", '<a:buChar char="#"/>', '<a:buAutoNum type="arabicPeriod"/>');
    const file = written("Leeks.pptx", numbered);
    await ao("open", file);
    const path = slidePath(file, 1);
    writeFileSync(path, readFileSync(path, "utf8").replace(/^( *\{\w+\} 1\. )Rake it level$/mu, "$&\n$1Water it"));
    const saved = await ao("save", file);
    expect(saved.exit, saved.text).toBe(0);
    expect(marks(file), saved.text).toEqual(["Leek rows", "• Dig the bed", "1. Rake it level", "1. Water it", "Sow the leeks"]);
    expect(readFileSync(slidePath(file, 1), "utf8")).toMatch(/\} 2\. Water it$/mu);
  });
});
