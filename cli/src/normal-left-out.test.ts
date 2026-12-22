// A Word file that defines no Normal, as one with no styles part: a paragraph that names no style is Normal in Word, so
// a plain line typed in it, or a line whose tag is taken off, saves, where the save was refused for want of a style
// "Normal"; the look of its lines stays the file's own defaults.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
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
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { p, r } from "./testing/pond.ts";
import { mainXml, withStyles, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const RELS = "/word/_rels/document.xml.rels" as PartName;
/** A Word file of these blocks whose main part names no styles part. */
function unstyled(name: string, blocks: string): string {
  const file = wordFile(name, blocks);
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const read = partXml(opened.doc, RELS);
  if (read?.ok !== true) throw new Error("no relationships");
  const text = read.xml.text.replace(/<Relationship [^>]*\/styles"[^>]*\/>/u, "");
  expect(text).not.toBe(read.xml.text);
  const cut = replaceParts(opened.doc, [{ part: RELS, text }]);
  if (!cut.ok) throw new Error(cut.refusal.detail);
  writeFileSync(file, savePackage(cut.doc));
  return file;
}
const lines = (file: string): string[] =>
  bodyLines(file)
    .filter((l) => l !== "" && !l.includes("⟦end of"))
    .map((l) => l.replace(/^\{[^}]*\} ?/u, ""));

it("a new file made like one with no styles part takes plain lines, a heading and a list", async () => {
  const like = unstyled("Old mill.docx", p(r("The old wheel turns slowly.")));
  const file = join(dirname(like), "New mill.docx");
  expect((await runAo(["new", file, "--like", like], {})).exit).toBe(0);
  editBody(file, (ls) => [
    "# Rules",
    "Bring gloves.",
    "- Mind the step.",
    ...ls.filter((l) => l.includes("⟦end of")),
  ]);
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  expect(lines(file)).toEqual(["# Rules", "Bring gloves.", "- ⟨•⟩ Mind the step."]);
});

it.each([["directly"], ["with changes tracked", "--track"]])(
  "a line of a file whose styles part defines no Normal loses its tag, %s",
  async (_, ...flags) => {
    const quote = `<w:p><w:pPr><w:pStyle w:val="Quote"/></w:pPr>${r("Bring gloves.")}</w:p>`;
    const file = wordFile("Mill.docx", quote + quote.replace("gloves", "boots"));
    withStyles(
      file,
      '<w:style w:type="paragraph" w:styleId="Quote"><w:name w:val="Quote"/><w:rPr><w:i/></w:rPr></w:style>',
    );
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, (ls) => ls.map((l) => (l.includes("gloves") ? l.replace("[Quote] ", "") : l)));
    const out = await runAo(["save", file, ...flags], {});
    expect(out.exit, out.text).toBe(0);
    expect(lines(file).slice(0, 1)).toEqual(["Bring gloves."]);
    expect(mainXml(file, "/word/styles.xml")).toContain('w:default="1" w:styleId="Normal"');
  },
);
