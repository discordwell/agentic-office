// A piece turned by other than a right angle, copied by its lines on its own slide or onto another: the folder shows
// the box around its turned corners, and the copy keeps the piece's own size and turn at the place its line gives. A
// line that gives the copy another size is refused, as it is for the piece itself.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

const EMU = 914_400;
const EXT = `<a:ext cx="${3 * EMU}" cy="${EMU}"/>`;
const xfrm = (tag: string): string => `<${tag}:xfrm rot="1800000"><a:off x="${EMU}" y="${2 * EMU}"/>${EXT}</${tag}:xfrm>`;
const sp = (id: number, geom: string, how: string): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Box ${id}"/><p:cNvSpPr${geom === "rect" ? ' txBox="1"' : ""}/><p:nvPr/></p:nvSpPr><p:spPr>${how}<a:prstGeom prst="${geom}"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr wrap="square"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Moss by the wall</a:t></a:r></a:p></p:txBody></p:sp>`;
const GROUP = `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="95" name="Mossy"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm rot="1800000"><a:off x="${EMU}" y="${2 * EMU}"/>${EXT}<a:chOff x="${EMU}" y="${2 * EMU}"/><a:chExt cx="${3 * EMU}" cy="${EMU}"/></a:xfrm></p:grpSpPr>${sp(96, "roundRect", xfrm("a").replace(' rot="1800000"', ""))}</p:grpSp>`;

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
    ["a text box", sp(94, "rect", xfrm("a"))],
    ["a shape", sp(94, "roundRect", xfrm("a"))],
    ["a group", GROUP],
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

  it("is refused where its line gives the copy another size", async () => {
    const file = await mosses(sp(94, "rect", xfrm("a")));
    const s = await copied(file, 3, (l) => l.replace(/ w [\d.]+/u, " w 5.00"));
    expect(s.exit).toBe(1);
    expect(s.text).toMatch(/turned by other than a right angle/u);
    expect(turned(file, 3)).toEqual([]);
  });
});
