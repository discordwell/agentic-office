// A number typed before a new line's words is drawn once: a new box of `1. `, `2. ` lines is a numbered list on the
// slide, as PowerPoint makes of them, and keeps its numbers in the receipt. In a box the deck numbers, a new line's
// typed number is the marker the folder shows, so the deck's own numbering draws it once.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

function slideTwo(file: string): string {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error("the deck does not open");
  const read = partXml(opened.doc, "/ppt/slides/slide2.xml");
  return read?.ok === true ? read.xml.text : "";
}

/** Slide 2's runs' words, in order. */
const wordsOn = (file: string): string[] => [...slideTwo(file).matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((m) => m[1] ?? "");

/** The numbering of each of slide 2's paragraphs whose words `find` matches. */
const numbersOn = (file: string, find: RegExp): string[] =>
  [...slideTwo(file).matchAll(/<a:p>[^]*?<\/a:p>/gu)]
    .filter(([p]) => find.test(p))
    .map(([p]) => /<a:buAutoNum type="(\w+)"/u.exec(p)?.[1] ?? "none");

const BOX = "text box · x 0.90 y 2.00 w 11.50 h 3.00 · text 16 pt";

async function deckWith(name: string, lines: readonly string[]): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [`# slide · layout "${layout}"`, "title: Field reading", BOX, ...lines.map((l) => `  ${l}`), ""].join("\n"),
  );
  return file;
}

it("keeps the numbers typed before a new box's lines", async () => {
  const file = await deckWith("Field reading.pptx", ["1. notes on ferns", "2. mosses of the north"]);
  const saved = await ao("save", file);
  expect({
    said: /a text box added: "1\. notes on ferns \/ 2\. mosses of the north"/u.test(saved.text),
    drawn: wordsOn(file).filter((w) => /ferns|mosses/u.test(w)),
    numbered: numbersOn(file, /ferns|mosses/u),
    folder: readFileSync(slidePath(file, 2), "utf8").split("\n").filter((l) => /ferns|mosses/u.test(l)).map((l) => l.replace(/\{[a-z0-9]+\} /u, "")),
  }).toEqual({
    said: true,
    drawn: ["notes on ferns", "mosses of the north"],
    numbered: ["arabicPeriod", "arabicPeriod"],
    folder: ["  1. notes on ferns", "  2. mosses of the north"],
  });
});

it("draws a new line's typed number once in a box the deck numbers", async () => {
  const made = await deckWith("Field reading first.pptx", ["notes on ferns", "mosses of the north"]);
  expect((await ao("save", made, "--close")).exit).toBe(0);
  const auto = '<a:pPr marL="342900" indent="-342900"><a:buFont typeface="+mj-lt"/><a:buAutoNum type="arabicPeriod"/></a:pPr>';
  const bytes = partsRewritten(
    new Uint8Array(readFileSync(made)),
    (d) => (d.slides[1] === undefined ? [] : [d.slides[1].part]),
    (xml) => xml.replace(/<a:p>(?=<a:r>(?:(?!<\/a:p>).)*(?:ferns|mosses))/gu, `<a:p>${auto}`),
  );
  const file = written("Field reading again.pptx", bytes);
  expect((await ao("open", file)).exit).toBe(0);
  const path = slidePath(file, 2);
  const before = readFileSync(path, "utf8");
  expect(before).toMatch(/^ {2}\{[a-z0-9]+\} 2\. mosses of the north$/mu);
  writeFileSync(path, before.replace(/^( {2}\{[a-z0-9]+\} 2\. mosses of the north)$/mu, "$1\n  3. lichens on the gate"));
  const saved = await ao("save", file);
  expect({
    refused: /not written/iu.test(saved.text),
    drawn: wordsOn(file).filter((w) => /lichens/u.test(w)),
    folder: /^ {2}\{[a-z0-9]+\} 3\. lichens on the gate$/mu.test(readFileSync(path, "utf8")),
  }).toEqual({ refused: false, drawn: ["lichens on the gate"], folder: true });
});
