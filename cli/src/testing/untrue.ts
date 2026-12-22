// Word files of a few paragraphs and tables, edits of their body, and the receipt's lines on what a save left untrue.
import { readFileSync, writeFileSync } from "node:fs";
import { expect } from "vitest";
import {
  DEFAULT_LIMITS,
  openPackage,
  partXml,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { runAo } from "../cli.ts";
import { editBody } from "./files.ts";

const run = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
export const para = (text: string): string => `<w:p>${run(text)}</w:p>`;
export const noted = (text: string, note: number): string =>
  `<w:p>${run(text)}<w:r><w:footnoteReference w:id="${note}"/></w:r></w:p>`;
export const table = (...rows: readonly string[]): string => {
  const cells = (row: string): string[] => row.split("|").map((c) => c.trim());
  const grid = cells(rows[0] ?? "").map(() => '<w:gridCol w:w="2400"/>');
  return `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${grid.join("")}</w:tblGrid>${rows
    .map((r) => `<w:tr>${cells(r).map((c) => `<w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr>${para(c)}</w:tc>`).join("")}</w:tr>`)
    .join("")}</w:tbl>`;
};
export const picture = (alt: string): string =>
  `<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="457200" cy="457200"/><wp:docPr id="1" name="Picture 1" descr="${alt}"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"/></a:graphic></wp:inline></w:drawing></w:r></w:p>`;

/** The Word file on disk with its core properties' part passed through `edit`. */
export function editCore(file: string, edit: (xml: string) => string): string {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const part = "/docProps/core.xml" as PartName;
  const read = partXml(opened.doc, part);
  const r = replaceParts(opened.doc, [{ part, text: edit(read?.ok === true ? read.xml.text : "") }]);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
  return file;
}

/** Puts `to` for each `from` on the body's lines that hold `on`. */
export const put = (from: string, to: string, on = "") => (lines: string[]): string[] =>
  lines.map((l) => (l.includes(on) ? l.replaceAll(from, to) : l));

export type Edit = (lines: string[]) => string[];

export async function open(file: string): Promise<void> {
  const opened = await runAo(["open", file], {});
  expect(opened.exit, opened.text).toBe(0);
}

/** The receipt's lines on what the work so far left untrue, after a save of `edits` to the body. */
export async function next(file: string, ...edits: Edit[]): Promise<string[]> {
  for (const edit of edits) editBody(file, edit);
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(saved.text).toContain("Proven unchanged");
  return saved.text.split("\n").filter((l) => /still stands? in|was the sum of|left untrue|, and .* makes | makes .*, not |the record of versions|does not know of what|", which |stand for other items|since this work/u.test(l));
}

/** The same, of a file just opened. */
export async function left(file: string, ...edits: Edit[]): Promise<string[]> {
  await open(file);
  return next(file, ...edits);
}
