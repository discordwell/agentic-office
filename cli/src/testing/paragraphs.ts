// A paragraph of a Word file, and the file opened and its core properties edited.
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

const run = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
export const para = (text: string): string => `<w:p>${run(text)}</w:p>`;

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

export async function open(file: string): Promise<void> {
  const opened = await runAo(["open", file], {});
  expect(opened.exit, opened.text).toBe(0);
}
