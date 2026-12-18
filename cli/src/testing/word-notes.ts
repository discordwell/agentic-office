// A Word file as Word writes one with notes and multi-level lists, for ao's tests: footnotes and endnotes parts with
// Word's separators, each note in the note text style after its reference mark; the note styles; the settings' note
// properties; and numbering definitions the body's paragraphs number by. Its body is hand-written WordprocessingML.
import { readFileSync, writeFileSync } from "node:fs";
import {
  CONTENT_TYPES_PART,
  DEFAULT_LIMITS,
  openPackage,
  partXml,
  replaceParts,
  savePackage,
  XML_DECLARATION,
  type PartEdit,
} from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { wordFile } from "./word.ts";

const W =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const ML = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

type Kind = "footnote" | "endnote";
const cap = (k: Kind): string => (k === "footnote" ? "Footnote" : "Endnote");

/** A run of the note reference `id` of a kind, in its reference style, as Word writes one in the body. */
export const noteRef = (k: Kind, id: number): string =>
  `<w:r><w:rPr><w:rStyle w:val="${cap(k)}Reference"/></w:rPr><w:${k}Reference w:id="${id}"/></w:r>`;

const separators = (k: Kind): string =>
  ["separator", "continuationSeparator"]
    .map(
      (type, i) =>
        `<w:${k} w:type="${type}" w:id="${i - 1}"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:${type}/></w:r></w:p></w:${k}>`,
    )
    .join("");
const note = (k: Kind, id: number, text: string): string =>
  `<w:${k} w:id="${id}"><w:p><w:pPr><w:pStyle w:val="${cap(k)}Text"/></w:pPr><w:r><w:rPr><w:rStyle w:val="${cap(k)}Reference"/></w:rPr><w:${k}Ref/></w:r><w:r><w:t xml:space="preserve"> </w:t></w:r><w:r><w:t>${text}</w:t></w:r></w:p></w:${k}>`;
const noteStyles = (k: Kind): string =>
  `<w:style w:type="paragraph" w:styleId="${cap(k)}Text"><w:name w:val="${k} text"/><w:basedOn w:val="Normal"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style><w:style w:type="character" w:styleId="${cap(k)}Reference"><w:name w:val="${k} reference"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>`;

/** One level of a multi-level definition: its number's format and text, its indent. */
export const level = (k: number, text: string, left: number, hanging: number): string =>
  `<w:lvl w:ilvl="${k}"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${left}" w:hanging="${hanging}"/></w:pPr></w:lvl>`;

export interface WordMade {
  /** Footnote k's words, its id k + 1. */
  readonly footnotes?: readonly string[];
  /** Endnote k's words, its id k + 1. */
  readonly endnotes?: readonly string[];
  /** w:abstractNum elements and the w:num elements that use them, as Word writes them. */
  readonly numbering?: { readonly abstracts: string; readonly nums: string };
}

/** A part's text of a Word file on disk; "" when it has none. */
export function partText(file: string, name: string): string {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const read = partXml(opened.doc, name);
  return read?.ok === true ? read.xml.text : "";
}

/** `name` with this body (w and r bound) and `made`'s notes and lists, in a folder of its own. */
export function wordMadeFile(name: string, body: string, made: WordMade): string {
  const file = wordFile(name, body);
  const notesOf = (k: Kind): readonly string[] =>
    (k === "footnote" ? made.footnotes : made.endnotes) ?? [];
  const kinds = (["footnote", "endnote"] as const).filter((k) => notesOf(k).length > 0);
  const styles = partText(file, "/word/styles.xml").replace(
    "</w:styles>",
    `${kinds.map(noteStyles).join("")}</w:styles>`,
  );
  const props = kinds
    .map((k) => `<w:${k}Pr><w:${k} w:id="-1"/><w:${k} w:id="0"/></w:${k}Pr>`)
    .join("");
  const settings = partText(file, "/word/settings.xml").replace("<w:compat>", `${props}<w:compat>`);
  const numbering = partText(file, "/word/numbering.xml")
    .replace(/<w:num /u, `${made.numbering?.abstracts ?? ""}<w:num `)
    .replace("</w:numbering>", `${made.numbering?.nums ?? ""}</w:numbering>`);
  const edits: PartEdit[] = [
    { part: "/word/styles.xml" as PartName, text: styles },
    { part: "/word/settings.xml" as PartName, text: settings },
    { part: "/word/numbering.xml" as PartName, text: numbering },
    ...kinds.map((k) => ({
      part: `/word/${k}s.xml` as PartName,
      text: `${XML_DECLARATION}<w:${k}s ${W}>${separators(k)}${notesOf(k)
        .map((t, i) => note(k, i + 1, t))
        .join("")}</w:${k}s>`,
    })),
    {
      part: CONTENT_TYPES_PART,
      text: partText(file, CONTENT_TYPES_PART).replace(
        "</Types>",
        `${kinds.map((k) => `<Override PartName="/word/${k}s.xml" ContentType="${ML}.${k}s+xml"/>`).join("")}</Types>`,
      ),
    },
    {
      part: "/word/_rels/document.xml.rels" as PartName,
      text: partText(file, "/word/_rels/document.xml.rels").replace(
        "</Relationships>",
        `${kinds.map((k) => `<Relationship Id="rIdNotes${k}" Type="${REL}/${k}s" Target="${k}s.xml"/>`).join("")}</Relationships>`,
      ),
    },
  ];
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const r = replaceParts(opened.doc, edits);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
  return file;
}
