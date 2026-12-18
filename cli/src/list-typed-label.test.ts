// New lines with a typed number, 2A and 2B, written between items 2 and 3 of a numbered list in the look of item 2: a
// save that would make them items of the list, and so renumber the items after them, writes neither, and says the
// number each would take, the number item 3 would take, and the line that keeps a typed number out of the list with
// the items' indent; that line, written, reads back as written and leaves every item its number.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import {
  DEFAULT_LIMITS,
  openPackage,
  partXml,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, reopenedLines } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const p = (t: string): string => `<w:p><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
const item = (text: string): string =>
  `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="21"/></w:numPr></w:pPr><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
/** A list level indented 709 twips with a hanging indent of 709: 35.45 pt each. */
const LEVEL =
  '<w:abstractNum w:abstractNumId="21"><w:multiLevelType w:val="hybridMultilevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="709" w:hanging="709"/></w:pPr></w:lvl></w:abstractNum>';

function survey(): string {
  const file = wordFile(
    "Gable notes.docx",
    [
      p("Findings:"),
      item("The roof leaks at the north gable."),
      item("The gutters need clearing every autumn."),
      item("The east wall shows damp below the sill."),
      item("The cellar floods after heavy rain."),
      p("Signed for the trustees."),
    ].join(""),
  );
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const part = "/word/numbering.xml" as PartName;
  const read = partXml(opened.doc, part);
  const xml = (read?.ok === true ? read.xml.text : "")
    .replace(/(<w:numbering[^>]*>)/u, `$1${LEVEL}`)
    .replace(
      "</w:numbering>",
      '<w:num w:numId="21"><w:abstractNumId w:val="21"/></w:num></w:numbering>',
    );
  const r = replaceParts(opened.doc, [{ part, text: xml }]);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
  return file;
}

const ADDED = ["2A⇥The downpipe at the porch is cracked.", "2B⇥The porch roof needs new lead."];
const labels = (lines: readonly string[]): string[] =>
  lines.flatMap((l) => {
    const m = /⟨([^⟩]*)⟩ (.*)$/u.exec(l);
    return m === null ? [] : [`${m[1]} ${m[2]}`];
  });

it("in the look of an item they would join the list: the save says where, and the line that keeps them out", async () => {
  const file = survey();
  await runAo(["open", file], {});
  const two = /^\{([0-9a-z]{6})\}/u.exec(
    bodyLines(file).find((l) => l.includes("gutters")) ?? "",
  )?.[1];
  editBody(file, (ls) =>
    ls.flatMap((l) =>
      l.includes("gutters") ? [l, ...ADDED.map((a) => `[like {${two}}] ${a}`)] : [l],
    ),
  );
  const refused = await runAo(["save", file], {});
  expect({ exit: refused.exit, labels: labels(await reopenedLines(file)) }).toEqual({
    exit: 1,
    labels: [
      "1. The roof leaks at the north gable.",
      "2. The gutters need clearing every autumn.",
      "3. The east wall shows damp below the sill.",
      "4. The cellar floods after heavy rain.",
    ],
  });
  const said = refused.text.split("\n");
  const at = (words: string): number => said.findIndex((l) => l.includes(words));
  const first = said[at("line 4:")] ?? "";
  expect(first, refused.text).toMatch(/item "3\."/u);
  expect(first).toMatch(/"3\." would become "5\."/u);
  const instead = said.flatMap((l) => /^ {2}write instead: (.*)$/u.exec(l)?.[1] ?? []);
  expect(instead).toEqual(ADDED.map((a) => `[indent 35.45 pt · hanging 35.45 pt] ${a}`));

  editBody(file, (ls) =>
    ls.map((l) => instead.find((x) => l.endsWith(x.slice(x.indexOf("]") + 2))) ?? l),
  );
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  const lines = await reopenedLines(file);
  expect(labels(lines)).toEqual([
    "1. The roof leaks at the north gable.",
    "2. The gutters need clearing every autumn.",
    "3. The east wall shows damp below the sill.",
    "4. The cellar floods after heavy rain.",
  ]);
  expect(
    lines.filter((l) => l.includes("⇥")).map((l) => l.replace(/^\{[0-9a-z]{6}\} /u, "")),
  ).toEqual(ADDED.map((a) => `[indent 35.45 pt · hanging 35.45 pt] ${a}`));
});
