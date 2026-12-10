// A new bulleted list takes the bullet of the document's own bulleted lists; in a file that defines List Bullet or List
// Number, a new list takes that style and the style's own bullet or numbering; where the document has none, Word's
// default bullet: Symbol's U+F0B7 at normal weight. A definition no paragraph and no style uses, as some generators
// leave in every file they write, is no list of the document's.
import { readFileSync, writeFileSync } from "node:fs";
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
import { editBody, removeCopies } from "./testing/files.ts";
import { editStyles, mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const NUMBERING = "/word/numbering.xml" as PartName;
const para = (text: string, numId?: number): string =>
  `<w:p>${numId === undefined ? "" : `<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="${numId}"/></w:numPr></w:pPr>`}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const level = (k: number, glyph: string): string =>
  `<w:lvl w:ilvl="${k}"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="${glyph}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${720 * (k + 1)}" w:hanging="360"/></w:pPr></w:lvl>`;

/**
 * A file whose numbering part also holds a heavy-dot bullet definition, numId 30, used by `blocks` or not, and which
 * defines no List Bullet style, whose bullet a new list would take.
 */
function withDots(blocks: string): string {
  const file = wordFile("Guide.docx", blocks);
  editStyles(file, (xml) =>
    xml.replace(/<w:style [^>]*w:styleId="ListBullet"[\s\S]*?<\/w:style>/u, ""),
  );
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const read = partXml(opened.doc, NUMBERING);
  const dots = `<w:abstractNum w:abstractNumId="30"><w:multiLevelType w:val="hybridMultilevel"/>${level(0, "●")}${level(1, "○")}</w:abstractNum>`;
  const text = (read?.ok === true ? read.xml.text : "")
    .replace(/(<w:numbering[^>]*>)/u, `$1${dots}`)
    .replace(
      "</w:numbering>",
      '<w:num w:numId="30"><w:abstractNumId w:val="30"/></w:num></w:numbering>',
    );
  const r = replaceParts(opened.doc, [{ part: NUMBERING, text }]);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
  return file;
}

/** The list the paragraph holding `words` is in, by its w:numId. */
const numIdOf = (file: string, words: string): string | undefined =>
  /<w:numId w:val="(\d+)"/u.exec(
    [...mainXml(file).matchAll(/<w:p\b[\s\S]*?<\/w:p>/gu)].find((m) => m[0].includes(words))?.[0] ??
      "",
  )?.[1];

/** The first level, as markup, of the list the paragraph holding `words` is in. */
function firstLevel(file: string, words: string): string {
  const numId = numIdOf(file, words);
  const numbering = mainXml(file, NUMBERING);
  const abstract = new RegExp(
    `<w:num w:numId="${numId}"[^>]*>\\s*<w:abstractNumId w:val="(\\d+)"`,
    "u",
  ).exec(numbering)?.[1];
  const def = new RegExp(
    `<w:abstractNum [^>]*w:abstractNumId="${abstract}"[\\s\\S]*?</w:abstractNum>`,
    "u",
  ).exec(numbering)?.[0];
  return /<w:lvl w:ilvl="0"[\s\S]*?<\/w:lvl>/u.exec(def ?? "")?.[0] ?? "";
}

/** The first level's bullet and its font, of the list the paragraph holding `words` is in. */
function bulletOf(file: string, words: string): { glyph: string | null; font: string | null } {
  const first = firstLevel(file, words);
  return {
    glyph: /<w:lvlText w:val="([^"]*)"/u.exec(first)?.[1] ?? null,
    font: /<w:rFonts [^>]*w:ascii="([^"]*)"/u.exec(first)?.[1] ?? null,
  };
}

const bulleted = (lines: string[]): string[] =>
  lines.map((l) => l.replace(/^(\{[0-9a-z]{6}\}) (Bring water\.|Wear boots\.)$/u, "$1 - $2"));

describe("a new bulleted list", () => {
  it("where the document shows no bulleted list, takes Word's default bullet, not a definition no list uses", async () => {
    const file = withDots(
      [para("Before the walk:"), para("Bring water."), para("Wear boots.")].join(""),
    );
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, bulleted);
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(bulletOf(file, "Bring water.")).toEqual({ glyph: "\uF0B7", font: "Symbol" });
  });

  it("takes the bullet of the document's own bulleted list", async () => {
    const file = withDots(
      [
        para("Kit:"),
        para("A map.", 30),
        para("Before the walk:"),
        para("Bring water."),
        para("Wear boots."),
      ].join(""),
    );
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, bulleted);
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(bulletOf(file, "Bring water.").glyph).toBe("●");
  });
});

/** The file's numbering part's text through `edit`. */
function editNumbering(file: string, edit: (xml: string) => string): void {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const read = partXml(opened.doc, NUMBERING);
  const r = replaceParts(opened.doc, [
    { part: NUMBERING, text: edit(read?.ok === true ? read.xml.text : "") },
  ]);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
}

/** The paragraph style of the paragraph holding `words`. */
const styleOf = (file: string, words: string): string | null =>
  /<w:pStyle w:val="([^"]*)"/u.exec(
    [...mainXml(file).matchAll(/<w:p\b[\s\S]*?<\/w:p>/gu)].find((m) => m[0].includes(words))?.[0] ??
      "",
  )?.[1] ?? null;

describe("a new list in a file that defines List Bullet and List Number", () => {
  it("takes those styles and their own bullet and numbering, not a definition nothing uses", async () => {
    const file = wordFile(
      "Report.docx",
      [
        "Points to note:",
        "Bring water.",
        "Wear boots.",
        "Steps:",
        "Book the hall.",
        "Send the notice.",
      ]
        .map((t) => para(t))
        .join(""),
    );
    // As a template ships them: List Bullet's dash and List Number's "1)", and a square and a "[1]" nothing uses.
    const plain = (id: number, fmt: string, text: string): string =>
      `<w:abstractNum w:abstractNumId="${id}"><w:multiLevelType w:val="hybridMultilevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>`;
    editNumbering(file, (xml) =>
      xml
        .replace(/(<w:abstractNum w:abstractNumId="0">[\s\S]*?<w:lvlText w:val=")[^"]*/u, "$1–")
        .replace(/(<w:abstractNum w:abstractNumId="1">[\s\S]*?<w:lvlText w:val=")[^"]*/u, "$1%1)")
        .replace(
          /(<w:numbering[^>]*>)/u,
          `$1${plain(30, "bullet", "▪")}${plain(31, "decimal", "[%1]")}`,
        )
        .replace(
          "</w:numbering>",
          '<w:num w:numId="30"><w:abstractNumId w:val="30"/></w:num><w:num w:numId="31"><w:abstractNumId w:val="31"/></w:num></w:numbering>',
        ),
    );
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, (lines) =>
      lines.map((l) =>
        l
          .replace(/^(\{[0-9a-z]{6}\}) (Bring water\.|Wear boots\.)$/u, "$1 - $2")
          .replace(/^(\{[0-9a-z]{6}\}) Book the hall\.$/u, "$1 1. Book the hall.")
          .replace(/^(\{[0-9a-z]{6}\}) Send the notice\.$/u, "$1 2. Send the notice."),
      ),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect({
      bullets: ["Bring water.", "Wear boots."].map((w) => [
        styleOf(file, w),
        bulletOf(file, w).glyph,
      ]),
      numbers: ["Book the hall.", "Send the notice."].map((w) => [
        styleOf(file, w),
        bulletOf(file, w).glyph,
      ]),
    }).toEqual({
      bullets: [
        ["ListBullet", "–"],
        ["ListBullet", "–"],
      ],
      numbers: [
        ["ListNumber", "%1)"],
        ["ListNumber", "%1)"],
      ],
    });
    expect(numIdOf(file, "Send the notice.")).toBe(numIdOf(file, "Book the hall."));
  });

  it("typed in a form of its own with no numbered list beside it, takes List Number's definition in that form", async () => {
    const file = wordFile(
      "Report.docx",
      ["Steps:", "Book the hall.", "End."].map((t) => para(t)).join(""),
    );
    // List Number's own indent, which Word's plain levels do not have.
    editNumbering(file, (xml) =>
      xml.replace(
        /(<w:abstractNum w:abstractNumId="1">[\s\S]*?)<w:ind [^>]*\/>/u,
        '$1<w:ind w:left="567" w:hanging="283"/>',
      ),
    );
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, (lines) =>
      lines.map((l) => l.replace(/^(\{[0-9a-z]{6}\}) Book the hall\.$/u, "$1 - a) Book the hall.")),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    const first = firstLevel(file, "Book the hall.");
    expect({
      style: styleOf(file, "Book the hall."),
      format: /<w:numFmt w:val="([^"]*)"/u.exec(first)?.[1] ?? null,
      text: /<w:lvlText w:val="([^"]*)"/u.exec(first)?.[1] ?? null,
      indent: /<w:ind w:left="(\d+)"/u.exec(first)?.[1] ?? null,
    }).toEqual({ style: "ListNumber", format: "lowerLetter", text: "%1)", indent: "567" });
  });
});
