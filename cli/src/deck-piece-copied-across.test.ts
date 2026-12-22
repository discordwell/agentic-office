// A group, a card, a table or a picture taken to another slide by its lines: with its own lines where they were, the
// save writes the copy, its look and its picture with it, then what the lines change, whether they kept their anchors
// or not. A line that joins two boxes of a copied group joins their copies, one joined to a box outside it is joined to
// none. Lines cut from their slide and put on one the save adds are not written there, and the save after makes the copy.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import { ao, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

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

  it("copy a group a second time on its own slide", async () => {
    const file = await leeks("Leek twice.pptx");
    pasted(file, 2, as(linesOf(file, 2, /group "/u)).map((l) => l.replace("y 1.85 w 12.00", "y 4.40 w 12.00").replace("Lift", "Store")));
    const s = await ao("save", file);
    expect(s.exit).toBe(0);
    const cards = (heading: string): string[] =>
      ["Sow", "Two rows by the hedge", "Weed", "Hoe between the rows", heading, "Before the frost"];
    expect(wordsIn(slideXml(file, 2))).toEqual(["Leek rows", ...cards("Lift"), ...cards("Store")]);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("copy one card of a group to the slide's top level", async () => {
    const file = await leeks("Leek card.pptx");
    const card = linesOf(file, 2, /^ {2}\{[a-z0-9]+\} rounded rectangle/u);
    pasted(file, 4, as(card).map((l) => l.replace("Two rows by the hedge", "One row of beans")));
    const s = await ao("save", file);
    expect(s.exit).toBe(0);
    const now = slideXml(file, 4);
    expect(wordsIn(now)).toEqual(["Bean rows", "Sow", "One row of beans"]);
    expect(looks(now).at(-1)).toBe(looks(slideXml(file, 2)).find((x) => x.includes("roundRect")));
    expect(now).not.toContain("<p:grpSp>");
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

  it("copy a table a second time on its slide with its cells' own fills, and one of them changed", async () => {
    const file = await leeks("Leek fills.pptx");
    const text = readFileSync(slidePath(file, 3), "utf8");
    const [, hedge = "", wall = ""] = /\| \{(\w+)\} Hedge [^\n]*\n *\| \{(\w+)\} Wall /u.exec(text) ?? [];
    writeFileSync(
      slidePath(file, 3),
      text.replace(/^(\{\w+\} content · table .*)$/mu, `$1 · cell fills {${hedge}} accent1, {${wall}} accent2`),
    );
    const filled = await ao("save", file);
    expect(filled.exit, filled.text).toBe(0);
    pasted(file, 3, as(linesOf(file, 3, /table 3 × 2/u)).map((l) => l.replace(/x [\d.]+ y [\d.]+/u, "x 0.60 y 4.60").replace("Wall", "Ditch")));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    const cells = all(slideXml(file, 3), /<a:tc>.*?<\/a:tc>/gsu).map((c) => [/<a:t>([^<]*)/u.exec(c)?.[1], /<a:tcPr.*?schemeClr val="(accent\d)"/su.exec(c)?.[1]]);
    const has = (words: string, fill: string): number => cells.filter(([w, f]) => w === words && f === fill).length;
    expect([has("Hedge", "accent1"), has("Wall", "accent2"), has("Ditch", "accent2")]).toEqual([2, 1, 1]);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("copy a picture, whose image file the slide then names too", async () => {
    const file = await leeks("Leek picture.pptx");
    pasted(file, 4, as(linesOf(file, 3, /picture "/u)).map((l) => l.replace("x 11.00", "x 9.00")));
    const s = await ao("save", file);
    expect(s.exit).toBe(0);
    const image = (n: number): string[] =>
      all(deckPart(file, `/ppt/slides/_rels/slide${n}.xml.rels`), /Target="([^"]*media[^"]*)"/gu);
    expect(image(4)).toEqual(image(3));
    expect(image(4)).toHaveLength(1);
    expect(await reread(file, 4)).toMatch(/ picture "[^"]*" · x 9\.00 y 0\.50 w 1\.00 h 1\.00\n {2}alt: A blue dot$/mu);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("copy a group onto a new slide in the save that adds it", async () => {
    const file = await leeks("Leek slide.pptx");
    const group = as(linesOf(file, 2, /group "/u)).map((l) => l.replace("Before the frost", "After the frost"));
    writeFileSync(
      join(`${file}.ao`, "slides", "04a.md"),
      ['# slide · layout "Title Only"', "title: Rows again", ...group, ""].join("\n"),
    );
    const s = await ao("save", file);
    expect(s.text).not.toMatch(/not written|no ink in its content area/iu);
    expect(s.exit).toBe(0);
    expect(wordsIn(slideXml(file, 5))).toEqual(["Rows again", "Sow", "Two rows by the hedge", "Weed", "Hoe between the rows", "Lift", "After the frost"]);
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

it("names a group cut from its slide for one the save adds with what makes a copy of it, which the next save writes", async () => {
  const file = await leeks("Leek cut.pptx");
  const group = linesOf(file, 2, /group "/u);
  const own = slidePath(file, 2);
  writeFileSync(own, readFileSync(own, "utf8").replace(/^\{[a-z0-9]+\} group "[^\n]*\n(?: {2}[^\n]*\n)+/mu, ""));
  writeFileSync(join(`${file}.ao`, "slides", "04a.md"), ['# slide · layout "Title Only"', "title: Rows again", ...group, ""].join("\n"));
  const s = await ao("save", file);
  expect(s.exit).toBe(1);
  expect(s.text).toMatch(
    /^- slides\/04a\.md line 3: not written: \{[a-z0-9]+\} is a piece of another slide, and a save moves none to a slide it adds: its own lines are back there, so save again as it stands, and these lines, with their anchors or without, are written as a copy of it here$/mu,
  );
  const next = await ao("save", file);
  expect(next.text).toMatch(/: a group added at .*, a copy of \{[a-z0-9]+\} of slide 2$/mu);
  expect(next.exit).toBe(0);
  expect(await reread(file, 2)).toMatch(/ group "/u);
});
