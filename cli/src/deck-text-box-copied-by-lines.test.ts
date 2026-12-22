// A text box or shape whose words are of several sizes and colours, its lines typed again without their anchors, on its
// own slide or another: the line names a list of colours and a range of sizes, as no new box's line does, so the save
// copies the box they stand on, each run in its look, then writes the words that changed.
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

/** A deck of three slides, the second with a text box and a shape of two sizes and two colours each. */
async function mosses(name: string): Promise<string> {
  const made = written(`new ${name}`, new Uint8Array());
  rmSync(made);
  expect((await ao("new", made)).exit).toBe(0);
  for (const [f, title] of [["01a.md", "Mosses"], ["01b.md", "Ferns"]] as const)
    writeFileSync(join(`${made}.ao`, "slides", f), `# slide · layout "Title Only"\ntitle: ${title}\n`);
  expect((await ao("save", made, "--close")).exit).toBe(0);
  const both = `${box(91, "rect", 1.8, "<a:noFill/>")}${box(92, "roundRect", 3.2, PALE)}`;
  const file = written(
    name,
    partsRewritten(
      new Uint8Array(readFileSync(made)),
      (d) => (d.slides[1] === undefined ? [] : [d.slides[1].part]),
      (xml) => xml.replace("</p:spTree>", `${both}</p:spTree>`),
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
