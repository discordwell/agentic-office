// Files with lists for ao's tests, as ao writes them from its own new file and as another tool writes them (items in
// Normal with a w:numPr, no List Bullet or List Number style nor their lists), and what a list item's paragraph and
// its list's definition hold once saved.
import {
  DEFAULT_LIMITS,
  openPackage,
  partXml,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { expect } from "vitest";
import { runAo } from "../cli.ts";
import { editBody, reopenedLines, written } from "./files.ts";
import { wordMadeFile } from "./word-notes.ts";
import { mainXml } from "./word.ts";

/** `name` as ao makes it: a new file whose body these folder lines write. */
export async function aoMade(name: string, lines: readonly string[]): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => [...lines, ...ls.filter((l) => !/^\{[0-9a-z]{6}\} *$/u.test(l))]);
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  return file;
}

const run = (s: string): string => `<w:r><w:t xml:space="preserve">${s}</w:t></w:r>`;
/** A paragraph of these words and properties. */
export const para = (s: string, pPr = ""): string =>
  `<w:p>${pPr === "" ? "" : `<w:pPr>${pPr}</w:pPr>`}${run(s)}</w:p>`;
/** An item of list `id` at the first level, in Normal. */
export const item = (s: string, id: number): string =>
  para(s, `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${id}"/></w:numPr>`);

/**
 * `name` as another tool writes it: this body, these w:abstractNum and w:num elements, and no List Bullet or List
 * Number style nor their lists, which ao's own new file has.
 */
export function otherTool(name: string, body: string, abstracts: string, nums: string): string {
  const file = wordMadeFile(name, body, { numbering: { abstracts, nums } });
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const edit = (part: string, cut: RegExp) => {
    const read = partXml(opened.doc, part);
    return {
      part: part as PartName,
      text: (read?.ok === true ? read.xml.text : "").replace(cut, ""),
    };
  };
  const r = replaceParts(opened.doc, [
    edit(
      "/word/styles.xml",
      /<w:style [^>]*w:styleId="List(?:Bullet|Number)"[\s\S]*?<\/w:style>/gu,
    ),
    edit(
      "/word/numbering.xml",
      /<w:abstractNum w:abstractNumId="[01]">[\s\S]*?<\/w:abstractNum>|<w:num w:numId="[12]">[\s\S]*?<\/w:num>/gu,
    ),
  ]);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
  return file;
}

/** The paragraph holding `words`: its style id and its list's w:numId. */
export function paragraphOf(
  file: string,
  words: string,
): { readonly style: string | null; readonly numId: string | null } {
  const p =
    [...mainXml(file).matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)].find((m) => m[0].includes(words))?.[0] ??
    "";
  return {
    style: /<w:pStyle w:val="([^"]*)"/u.exec(p)?.[1] ?? null,
    numId: /<w:numId w:val="(\d+)"/u.exec(p)?.[1] ?? null,
  };
}

/** List `numId`'s first level as its definition writes it: its format, text, first number and indent. */
export function firstLevel(file: string, numId: string | null): string {
  const numbering = mainXml(file, "/word/numbering.xml");
  const abstract = new RegExp(
    `<w:num w:numId="${numId}"[^>]*>\\s*<w:abstractNumId w:val="(\\d+)"`,
    "u",
  ).exec(numbering)?.[1];
  const def = new RegExp(
    `<w:abstractNum [^>]*w:abstractNumId="${abstract}"[\\s\\S]*?</w:abstractNum>`,
    "u",
  ).exec(numbering)?.[0];
  const l = /<w:lvl w:ilvl="0"[\s\S]*?<\/w:lvl>/u.exec(def ?? "")?.[0] ?? "";
  const v = (name: string): string =>
    new RegExp(`<w:${name} w:val="([^"]*)"`, "u").exec(l)?.[1] ?? "none";
  const ind = /<w:ind w:left="(\d+)" w:hanging="(\d+)"/u.exec(l);
  return `${v("numFmt")} ${v("lvlText")} from ${v("start")} at ${ind?.[1] ?? "-"}/${ind?.[2] ?? "-"}`;
}

/** The computed numbers of the lines holding these words, in the folder laid out anew. */
export async function numbersOf(file: string, ...words: string[]): Promise<(string | null)[]> {
  const lines = await reopenedLines(file);
  return words.map((w) => /⟨([^⟩]*)⟩/u.exec(lines.find((l) => l.includes(w)) ?? "")?.[1] ?? null);
}

/** The file opened, its body through `edit`, and saved with `flags`. */
export async function savedWith(
  file: string,
  flags: readonly string[],
  edit: (lines: string[]) => string[],
): Promise<void> {
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, edit);
  const saved = await runAo(["save", file, ...flags], {});
  expect(saved.exit, saved.text).toBe(0);
}

/** A direct save and a tracked one. */
export const SAVES = [
  { how: "direct", flags: [] },
  { how: "tracked", flags: ["--track"] },
] as const;
