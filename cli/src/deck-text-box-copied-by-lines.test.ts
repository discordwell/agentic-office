// A text box or shape whose words are of several sizes and colours, or whose line shows its inset or that it does not
// fit itself to its words, its lines typed again without their anchors, on its own slide, another or a new one: the line
// names what no new box's does, so the save copies the box they stand on, each run in its look, then writes the words
// that changed. A fact no text box of the deck has is refused as before.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

const EMU = 914_400;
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
    ["a text box on its own slide", / text box · /u, 2],
    ["a text box on another slide", / text box · /u, 3],
    ["a shape on its own slide", / rounded rectangle · /u, 2],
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

/** A text box with no inset at its sides that keeps its size, in the plain look of its deck. */
const INSET = `<p:sp><p:nvSpPr><p:cNvPr id="93" name="Box 93"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${EMU}" y="${2 * EMU}"/><a:ext cx="${5 * EMU}" cy="${EMU}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square" lIns="0" rIns="0"><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p>${run("Moss by the wall", 'sz="1800"', "404040")}</a:p></p:txBody></p:sp>`;

describe("a text box whose line shows a fact no new one takes, typed again without its anchors", () => {
  const typedAt = (file: string): string =>
    (readFileSync(slidePath(file, 2), "utf8").split("\n").find((l) => / text box · /u.test(l)) ?? "")
      .replace(/^\{\w+\} /u, "")
      .replace(/ y [\d.]+/u, " y 5.40")
      .replace("wall", "gate");

  it.each([
    ["its own slide", 2, null],
    ["another slide", 3, null],
    ["a new slide", 4, "03z.md"],
  ] as const)("is a copy of it on %s", async (_, n, fresh) => {
    const file = await mosses("Moss.pptx", INSET);
    const line = typedAt(file);
    expect(line).toMatch(/ · autofit off · .*inset l 0\.00/u);
    const path = fresh === null ? slidePath(file, n) : join(`${file}.ao`, "slides", fresh);
    writeFileSync(path, `${fresh === null ? readFileSync(path, "utf8").trimEnd() : '# slide · layout "Title Only"\ntitle: Lichens'}\n${line}\n`);
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    const made = /<p:sp>(?:(?!<\/p:sp>).)*Moss by the gate(?:(?!<\/p:sp>).)*<\/p:sp>/su.exec(deckPart(file, `/ppt/slides/slide${n}.xml`))?.[0] ?? "";
    expect(made).toContain('<a:bodyPr wrap="square" lIns="0" rIns="0"><a:noAutofit/></a:bodyPr>');
    expect(made).toContain(`y="${Math.round(5.4 * EMU)}"`);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("is refused by the fact where no box of the deck has it", async () => {
    const file = await mosses("Moss.pptx", INSET);
    const path = slidePath(file, 3);
    writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${typedAt(file).replace("inset l 0.00", "inset l 0.40")}\n`);
    const s = await ao("save", file);
    expect(s.exit).toBe(1);
    expect(s.text).toMatch(/not written: "autofit off" and "inset l 0\.40 [^"]*" are no facts a new text box takes/u);
  });
});

const FADE = '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="F2E6D9"/></a:gs><a:gs pos="100000"><a:srgbClr val="D9E8F5"/></a:gs></a:gsLst><a:lin ang="5400000"/></a:gradFill>';
const SHADE = '<a:effectLst><a:outerShdw blurRad="50800" dist="38100" dir="2700000"><a:srgbClr val="000000"><a:alpha val="40000"/></a:srgbClr></a:outerShdw></a:effectLst>';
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
    ["round corners", looked("roundRect", "<a:noFill/>", WRAPPED)],
    ["a shadow", looked("rect", `${PALE}${SHADE}`, WRAPPED)],
    ["words in its middle", looked("rect", PALE, '<a:bodyPr wrap="square" anchor="ctr"/>')],
    ["two columns", looked("rect", "<a:noFill/>", '<a:bodyPr wrap="square" numCol="2" spcCol="91440"/>')],
  ])("with its anchors is a copy of it, in its look: %s", async (_, piece) => {
    const file = await mosses("Moss.pptx", piece);
    const s = await again(file, true);
    expect(s.exit, s.text).toBe(0);
    expect(madeAs(file, "Moss by the gate")).toEqual(madeAs(file, "Moss by the wall"));
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("without its anchors is a copy of it where the line names a gradient, which no new text box takes", async () => {
    const file = await mosses("Moss.pptx", looked("rect", FADE, WRAPPED));
    expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(/ text box · .* on its own gradient/u);
    const s = await again(file, false);
    expect(s.exit, s.text).toBe(0);
    expect(madeAs(file, "Moss by the gate")).toEqual(madeAs(file, "Moss by the wall"));
  });
});
