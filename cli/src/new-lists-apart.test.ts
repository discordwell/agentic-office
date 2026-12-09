// New lists typed in one save. A new list typed after a paragraph that is no list item is a list of its own, numbered
// from its own first number, though another list of the save was typed alike; and a new list takes the look of the
// document's own lists of its kind, so the items the document had read as they did. On a Word file python-docx 1.1.2
// wrote (testing/other-tools.py), its numbered items in List Number, and on one numbered as Word writes a list
// restarted from a), its items in no style of their own.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import {
  DEFAULT_LIMITS,
  openPackage,
  partXml,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { bodyLines, copied, editBody, removeCopies, reopenedLines } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const pythonDocx = (): string =>
  copied(join(import.meta.dirname, "testing/python-docx-lists.docx"), "Doc.docx");

const para = (text: string, ppr = ""): string =>
  `<w:p>${ppr === "" ? "" : `<w:pPr>${ppr}</w:pPr>`}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const item = (text: string, numId: number): string =>
  para(text, `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${numId}"/></w:numPr>`);
const LEVEL =
  '<w:lvl w:ilvl="0" w:tplc="04090017"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%1)"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl>';

/** As Word writes two lists numbered a) over one definition, the second restarted: items with no style of their own. */
function wordLists(): string {
  const file = wordFile(
    "Lists.docx",
    [
      para("Intro."),
      item("Alpha one.", 20),
      item("Alpha two.", 20),
      item("Alpha three.", 20),
      para("Middle."),
      item("Beta one.", 22),
      item("Beta two.", 22),
      para("Reasons:"),
      para("The end."),
    ].join(""),
  );
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const part = "/word/numbering.xml" as PartName;
  const read = partXml(opened.doc, part);
  const text = (read?.ok === true ? read.xml.text : "")
    .replace(
      /(<w:numbering[^>]*>)/u,
      `$1<w:abstractNum w:abstractNumId="20"><w:nsid w:val="1A2B3C4D"/><w:multiLevelType w:val="hybridMultilevel"/><w:tmpl w:val="0409000F"/>${LEVEL}</w:abstractNum>`,
    )
    .replace(
      "</w:numbering>",
      '<w:num w:numId="20"><w:abstractNumId w:val="20"/></w:num><w:num w:numId="22"><w:abstractNumId w:val="20"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num></w:numbering>',
    );
  const r = replaceParts(opened.doc, [{ part, text }]);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
  return file;
}

/** Each line holding one of `words`, with its computed number between ⟨⟩ and its tags, less its anchor. */
const shown = (lines: readonly string[], ...words: string[]): (string | undefined)[] =>
  words.map((w) => lines.find((l) => l.includes(w))?.replace(/^\{[0-9a-z]{6}\} /u, ""));
const numbersOf = (lines: readonly string[], ...words: string[]): (string | null)[] =>
  shown(lines, ...words).map((l) => /⟨([^⟩]*)⟩/u.exec(l ?? "")?.[1] ?? null);
const after =
  (pairs: readonly (readonly [string, readonly string[]])[]) =>
  (ls: string[]): string[] =>
    ls.flatMap((l) => {
      const hit = pairs.find(([w]) => l.includes(w));
      return hit === undefined ? [l] : [l, ...hit[1]];
    });
/** The style ids of the paragraphs holding these words. */
const stylesOf = (file: string, ...words: string[]): (string | null)[] => {
  const paras = [...mainXml(file).matchAll(/<w:p\b[^>]*>[\s\S]*?<\/w:p>/gu)].map((m) => m[0]);
  return words.map((w) => {
    const p = paras.find((x) => x.includes(w)) ?? "";
    return /<w:pStyle w:val="([^"]*)"/u.exec(p)?.[1] ?? null;
  });
};

describe("two new lists typed in one save", () => {
  it.each([
    ["a)", ["- a) Cost.", "- b) Time."], ["- a) First.", "- b) Second."], ["a)", "b)", "a)", "b)"]],
    ["1.", ["1. Cost.", "2. Time."], ["1. First.", "2. Second."], ["1.", "2.", "1.", "2."]],
    [
      "3. after 1.",
      ["1. Cost.", "2. Time."],
      ["3. First.", "4. Second."],
      ["1.", "2.", "3.", "4."],
    ],
  ])("typed %s are two lists, each from its own first number", async (_, one, two, labels) => {
    const file = pythonDocx();
    await runAo(["open", file], {});
    editBody(
      file,
      after([
        ["Reasons:", one],
        ["The end.", two],
      ]),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    const lines = await reopenedLines(file);
    expect(numbersOf(lines, "Cost.", "Time.", "First.", "Second.")).toEqual(labels);
    expect(numbersOf(lines, "Number one.", "Number three.")).toEqual(["1.", "3."]);
  });
});

describe("a new list", () => {
  it("takes the style of the document's own numbered items, as python-docx's List Number", async () => {
    const file = pythonDocx();
    await runAo(["open", file], {});
    editBody(file, after([["Reasons:", ["- a) Cost.", "- b) Time."]]]));
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(stylesOf(file, "Cost.", "Time.", "Number one.")).toEqual([
      "ListNumber",
      "ListNumber",
      "ListNumber",
    ]);
    const lines = await reopenedLines(file);
    expect(shown(lines, "Cost.", "Time.")).toEqual(["- ⟨a)⟩ Cost.", "- ⟨b)⟩ Time."]);
  });

  it("keeps no style where the document's items have none, and their lines read as they did", async () => {
    const file = wordLists();
    await runAo(["open", file], {});
    const untouched = ["Alpha one.", "Alpha two.", "Alpha three.", "Beta one.", "Beta two."];
    const before = shown(bodyLines(file), ...untouched);
    editBody(
      file,
      after([
        ["Reasons:", ["- 1) One.", "- 2) Two.", "- 3) Three."]],
        ["The end.", ["- (i) First.", "- (ii) Second.", "- (iii) Third."]],
      ]),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(stylesOf(file, "One.", "First.")).toEqual([null, null]);
    const lines = await reopenedLines(file);
    expect(shown(lines, ...untouched)).toEqual(before);
    expect(numbersOf(lines, "One.", "Three.", "First.", "Third.")).toEqual([
      "1)",
      "3)",
      "(i)",
      "(iii)",
    ]);
  });
});
