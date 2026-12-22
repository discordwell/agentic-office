// A Word file with links for ao's tests, as Word writes them: w:hyperlink elements by relationship or bookmark, and
// HYPERLINK fields; and what a saved file's links lead to, read from its markup.
import { readFileSync, writeFileSync } from "node:fs";
import type { OpenDocument } from "@agentic-office/contracts";
import {
  acceptRevisions,
  DEFAULT_LIMITS,
  mainDocumentPart,
  mintInitialAnchors,
  openPackage,
  partXml,
  rejectRevisions,
  replaceParts,
  revisionsOf,
  savePackage,
} from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { expect } from "vitest";
import { runAo } from "../cli.ts";
import { bodyLines, editBody } from "./files.ts";
import { partText } from "./word-notes.ts";
import { mainXml, wordFile } from "./word.ts";

const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";
const STYLED = '<w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr>';

export const run = (text: string, rPr = ""): string =>
  `<w:r>${rPr}<w:t xml:space="preserve">${text}</w:t></w:r>`;
export const par = (...runs: string[]): string => `<w:p>${runs.join("")}</w:p>`;
/** A link by a relationship's id, or with "#" and a name to a bookmark. */
export const link = (to: string, text: string): string =>
  `<w:hyperlink ${to.startsWith("#") ? `w:anchor="${to.slice(1)}"` : `r:id="${to}"`} w:history="1">${run(text, STYLED)}</w:hyperlink>`;
/** The same as a complex HYPERLINK field with this code. */
export const linkField = (code: string, text: string): string =>
  `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${run(text, STYLED)}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
/** The same as a simple field, its code escaped for an attribute. */
export const simpleLink = (code: string, text: string): string =>
  `<w:fldSimple w:instr=" ${code} ">${run(text, STYLED)}</w:fldSimple>`;
export const bookmark = (id: number, name: string, inner: string): string =>
  `<w:bookmarkStart w:id="${id}" w:name="${name}"/>${inner}<w:bookmarkEnd w:id="${id}"/>`;

/** The relationship of a link to an outside address. */
export const relationship = (id: string, url: string): string =>
  `<Relationship Id="${id}" Type="${REL}" Target="${url}" TargetMode="External"/>`;

/** `name` with these blocks, its links' relationships by id, and with `styled` false no Hyperlink style. */
export function linkedFile(
  name: string,
  blocks: string,
  urls: Readonly<Record<string, string>>,
  styled = true,
): string {
  const file = wordFile(name, blocks);
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const text = (part: string): string => {
    const read = partXml(opened.doc, part);
    return read?.ok === true ? read.xml.text : "";
  };
  const rels = "/word/_rels/document.xml.rels";
  const made = Object.entries(urls)
    .map(([id, url]) => relationship(id, url))
    .join("");
  const styles = text("/word/styles.xml").replace(
    /<w:style [^>]*w:styleId="Hyperlink"[\s\S]*?<\/w:style>/u,
    "",
  );
  const own = `<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:rPr><w:color w:val="0563C1" w:themeColor="hyperlink"/><w:u w:val="single"/></w:rPr></w:style>`;
  const r = replaceParts(opened.doc, [
    {
      part: rels as PartName,
      text: text(rels).replace("</Relationships>", `${made}</Relationships>`),
    },
    {
      part: "/word/styles.xml" as PartName,
      text: styled ? styles.replace("</w:styles>", `${own}</w:styles>`) : styles,
    },
  ]);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
  return file;
}

/** What the w:hyperlink elements of a part lead to, as [words, address or "#" bookmark], in order. */
export function linksIn(file: string, part = "document"): [string, string][] {
  const rels = partText(file, `/word/_rels/${part}.xml.rels`);
  const target = (id: string): string =>
    new RegExp(`<Relationship [^>]*Id="${id}"[^>]*>`, "u")
      .exec(rels)?.[0]
      .match(/Target="([^"]*)"/u)?.[1] ?? "no relationship";
  return [
    ...partText(file, `/word/${part}.xml`).matchAll(
      /<w:hyperlink ([^>]*)>([\s\S]*?)<\/w:hyperlink>/gu,
    ),
  ].map((m) => {
    const id = /r:id="([^"]*)"/u.exec(m[1] ?? "")?.[1];
    const anchor = /w:anchor="([^"]*)"/u.exec(m[1] ?? "")?.[1];
    const words = [...(m[2] ?? "").matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/gu)].map((t) => t[1]);
    return [
      words.join(""),
      `${id === undefined ? "" : target(id)}${anchor === undefined ? "" : `#${anchor}`}`,
    ];
  });
}
/** The addresses the relationships of a part name, sorted. */
export const addressesOf = (file: string, part = "document"): string[] =>
  [
    ...partText(file, `/word/_rels/${part}.xml.rels`).matchAll(
      /<Relationship [^>]*hyperlink"[^>]*>/gu,
    ),
  ]
    .map((m) => /Target="([^"]*)"/u.exec(m[0])?.[1] ?? "")
    .sort();

/** The file's main part as accepting or rejecting its every change leaves it. */
export function decided(file: string, how: "accept" | "reject"): string {
  const r = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!r.ok) throw new Error(r.refusal.detail);
  let k = 0;
  const entropy = {
    bytes: (n: number) => new Uint8Array(n).map((_, i) => (i === n - 1 ? ++k : 0)),
  };
  const state = { doc: r.doc, anchors: mintInitialAnchors(r.doc, entropy) };
  const keys = revisionsOf(r.doc).entries.map((e) => e.key);
  const doc: OpenDocument = (
    how === "accept" ? acceptRevisions(state, keys) : rejectRevisions(state, keys)
  ).doc;
  const read = partXml(doc, mainDocumentPart(doc));
  return read?.ok === true ? read.xml.text : "";
}

/** The file opened, its body's lines edited by word pairs, and saved. */
export async function edited(
  file: string,
  pairs: readonly (readonly [string, string])[],
  ...flags: string[]
): Promise<{ readonly exit: number; readonly text: string }> {
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const all = bodyLines(file).join("\n");
  for (const [was] of pairs) expect(all).toContain(was);
  editBody(file, (ls) => ls.map((l) => pairs.reduce((s, [was, now]) => s.replace(was, now), l)));
  return runAo(["save", file, ...flags], {});
}
export const wordsOf = (xml: string): string =>
  [...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/gu)].map((m) => m[1]).join("");
/** The runs of a file's body that carry a link's style, by their words. */
export const styled = (file: string): string[] =>
  [...mainXml(file).matchAll(/<w:r(?: [^>]*)?>(?:(?!<\/w:r>)[\s\S])*?<\/w:r>/gu)]
    .filter((m) => m[0].includes('w:rStyle w:val="Hyperlink"'))
    .map((m) => wordsOf(m[0]));

/** A table's cell with these blocks. */
export const cell = (inner: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`;
