// What cannot come from a file into one joined of several is said before anything is made: a password that protects a
// file's text and a Strict file stop the join, each by its name with what to do; macros, a signature, a mail merge's
// list, a form's own prompts and a protection without a password stay behind, a line of the receipt each.
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partXml, replaceParts, savePackage, type PartEdit } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/lists.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
const ROOT = "/_rels/.rels" as PartName;
const MAIN_RELS = "/word/_rels/document.xml.rels" as PartName;
const TYPES = "/[Content_Types].xml" as PartName;
const SETTINGS = "/word/settings.xml" as PartName;

/** The file with these parts' text changed, and these parts new in it. */
function changed(file: string, edits: Readonly<Record<string, (xml: string) => string>>, fresh: readonly PartEdit[] = []): string {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const texts = Object.entries(edits).map(([part, edit]) => {
    const read = partXml(opened.doc, part as PartName);
    if (read?.ok !== true) throw new Error(`no ${part}`);
    const text = edit(read.xml.text);
    if (text === read.xml.text) throw new Error(`${part} is as it was`);
    return { part: part as PartName, text };
  });
  const r = replaceParts(opened.doc, [...texts, ...fresh]);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
  return file;
}
const relation = (id: string, type: string, target: string) => (xml: string): string =>
  xml.replace("</Relationships>", `<Relationship Id="${id}" Type="${type}" Target="${target}"/></Relationships>`);
const typed = (part: string, type: string) => (xml: string): string =>
  xml.replace("</Types>", `<Override PartName="${part}" ContentType="${type}"/></Types>`);
const setting = (xml: string) => (text: string): string => text.replace("<w:defaultTabStop", `${xml}<w:defaultTabStop`);

/** The files joined into whole.docx beside the first, and what ao said. */
async function joining(...from: readonly string[]): Promise<{ readonly whole: string; readonly exit: number; readonly text: string }> {
  const whole = join(dirname(from[0] ?? ""), "whole.docx");
  const out = await runAo(["new", whole, "--from", ...from], { PATH: "" });
  return { whole, exit: out.exit, text: out.text };
}
const wall = (): string => wordFile("wall.docx", para("Three joints have opened."));
const costs = (body = para("Two firms sent a price.")): string => wordFile("costs.docx", body);
const LOCK = '<w:documentProtection w:edit="readOnly" w:enforcement="1" w:cryptProviderType="rsaAES" w:cryptAlgorithmClass="hash" w:cryptAlgorithmType="typeAny" w:cryptAlgorithmSid="14" w:cryptSpinCount="100000" w:hash="q83vEjRWeJA=" w:salt="mrzZqrzN"/>';
/** The file with a macro project, under the name of a file with macros. */
function withMacros(file: string): string {
  const own = changed(
    file,
    {
      [TYPES]: (xml) =>
        typed("/word/vbaProject.bin", "application/vnd.ms-office.vbaProject")(
          xml.replace("application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml", "application/vnd.ms-word.document.macroEnabled.main+xml"),
        ),
      [MAIN_RELS]: relation("rIdVba", "http://schemas.microsoft.com/office/2006/relationships/vbaProject", "vbaProject.bin"),
    },
    [{ part: "/word/vbaProject.bin" as PartName, bytes: new Uint8Array([1, 2, 3]) }],
  );
  const named = own.replace(/\.docx$/u, ".docm");
  writeFileSync(named, readFileSync(own));
  return named;
}
/** The names of the parts of a file, from its ZIP directory. */
const partsOf = (file: string): string => readFileSync(file, "latin1");

describe("a file that cannot be joined", () => {
  it("is named with the others in the way: a password on its text, and Strict Open XML", async () => {
    const locked = changed(costs(), { [SETTINGS]: setting(LOCK) });
    const strict = changed(wordFile("dates.docx", para("Work can start in May.")), { [ROOT]: (xml) => xml.replace(`${REL}/officeDocument`, "http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument") });
    const r = await joining(wall(), locked, strict);
    expect(r.exit).toBe(2);
    expect(r.text).toMatch(/- costs\.docx is protected with a password \(Word's Restrict Editing\).*whoever has the password stops the protection/u);
    expect(r.text).toMatch(/- dates\.docx is saved as Strict Open XML.*Word Document \(\*\.docx\)/u);
    expect(existsSync(r.whole)).toBe(false);
  });

  it("for its password alone goes first, and its protection then holds for the whole file", async () => {
    const r = await joining(changed(costs(), { [SETTINGS]: setting(LOCK) }), wall());
    expect(r.exit, r.text).toBe(0);
    expect(mainXml(r.whole, SETTINGS)).toContain('w:hash="q83vEjRWeJA="');
    expect(r.text).toContain("only its password takes it off, in Word");
  });
});

describe("what stays behind of a joined file", () => {
  it("is its macros, whose file's words come, first or later, into a .docx with none", async () => {
    for (const first of [true, false]) {
      const macros = withMacros(costs());
      const r = await joining(...(first ? [macros, wall()] : [wall(), macros]));
      expect(r.exit, r.text).toBe(0);
      expect(r.text).toContain("- not in it from costs.docm: its macros, as a .docx holds none");
      expect(mainXml(r.whole)).toContain("Two firms sent a price.");
      expect(partsOf(r.whole)).not.toContain("vbaProject");
      expect(mainXml(r.whole, TYPES)).toContain("wordprocessingml.document.main+xml");
      expect(mainXml(r.whole, TYPES)).not.toContain("macroEnabled");
    }
  });

  it("is its signature, first or later", async () => {
    const sign = (file: string): string =>
      changed(
        file,
        { [ROOT]: relation("rIdSign", `${PACKAGE_REL}/digital-signature/origin`, "_xmlsignatures/origin.sigs"), [TYPES]: typed("/_xmlsignatures/origin.sigs", "application/vnd.openxmlformats-package.digital-signature-origin") },
        [{ part: "/_xmlsignatures/origin.sigs" as PartName, bytes: new Uint8Array(0) }],
      );
    for (const first of [true, false]) {
      const signed = sign(costs());
      const r = await joining(...(first ? [signed, wall()] : [wall(), signed]));
      expect(r.exit, r.text).toBe(0);
      expect(r.text).toContain("- not in it from costs.docx: its signature, which was of that file alone");
      expect(partsOf(r.whole)).not.toContain("_xmlsignatures");
    }
  });

  it("is a protection without a password, with the words that protect the whole file, and a mail merge's list", async () => {
    const form = changed(costs(), { [SETTINGS]: setting('<w:mailMerge><w:mainDocumentType w:val="formLetters"/></w:mailMerge><w:documentProtection w:edit="forms" w:enforcement="1"/>') });
    const r = await joining(wall(), form);
    expect(r.exit, r.text).toBe(0);
    expect(r.text).toContain('- not in it from costs.docx: its protection, restrict editing "forms only"');
    expect(r.text).toContain("- not in it from costs.docx: the link to its mail merge's list");
    expect(mainXml(r.whole, SETTINGS)).not.toMatch(/documentProtection|mailMerge/u);
  });

  it("is nothing said of files that come whole", async () => {
    const r = await joining(wall(), costs());
    expect(r.text).not.toContain("not in it from");
  });
});

describe("the fonts of joined files", () => {
  it("are each in the font table once, with what a reader without the font takes in its place", async () => {
    const font = (name: string, alt: string): string => `<w:font w:name="${name}"><w:altName w:val="${alt}"/></w:font>`;
    const table = (file: string, ...fonts: readonly string[]): string =>
      changed(
        file,
        { [MAIN_RELS]: relation("rIdFonts", `${REL}/fontTable`, "fontTable9.xml"), [TYPES]: typed("/word/fontTable9.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml") },
        [{ part: "/word/fontTable9.xml" as PartName, text: `<w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${fonts.join("")}</w:fonts>` }],
      );
    const r = await joining(table(wall(), font("Winchline", "Georgia")), table(costs(), font("Winchline", "Arial"), font("Slipway", "Verdana")));
    expect(r.exit, r.text).toBe(0);
    expect(mainXml(r.whole, "/word/fontTable9.xml").match(/<w:font .*?<\/w:font>/gu)).toEqual([font("Winchline", "Georgia"), font("Slipway", "Verdana")]);
  });
});
