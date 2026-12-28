// The calls as the tests of PDFs make them: by one author at one time, and what they give read back.
import { expect } from "vitest";
import { change, read, type ChangeOptions, type PdfChange, type PdfChanged, type PdfEdit, type PdfLine, type PdfReading, type ReadOptions, type Refusal } from "../../index.ts";
import { comparePdf } from "../between.ts";

export const NOW: Date = new Date("2027-03-02T09:00:00Z");
const BY: ChangeOptions = { author: "Ann Teal", now: NOW };

export async function reading(file: Uint8Array, options: ReadOptions = {}): Promise<PdfReading> {
  const r = await read(file, options);
  if (!r.ok || r.format !== "pdf") throw new Error(JSON.stringify(r));
  return r;
}
export const part = <P extends PdfLine["part"]>({ lines }: PdfReading, p: P): Extract<PdfLine, { part: P }>[] =>
  lines.filter((l): l is Extract<PdfLine, { part: P }> => l.part === p);

/** The file changed, its answer held to what `compare` finds between the two files, but for words that it does not say. */
export async function changed(file: Uint8Array, edits: readonly PdfEdit[], more: Partial<ChangeOptions> = {}): Promise<PdfChanged> {
  const r = await change(file, edits, { ...BY, ...more });
  if (!r.ok || r.format !== "pdf") throw new Error(JSON.stringify(r));
  const between = await comparePdf(file, r.file);
  expect(between.ok && between.changes.map((c) => c.id)).toEqual(r.changes.map((c) => c.id));
  if (!JSON.stringify(r.changes).includes("\u2026")) expect(between.ok && between.changes).toEqual(r.changes.map(({ edit: _, followed: __, ...c }) => c));
  return r;
}
export async function refused(file: Uint8Array, edits: readonly PdfEdit[], more: Partial<ChangeOptions> = {}): Promise<readonly Refusal[]> {
  const r = await change(file, edits, { ...BY, ...more });
  if (r.ok) throw new Error(JSON.stringify(r.changes));
  return r.refused;
}
export const said = (changes: readonly PdfChange[]): unknown[] =>
  changes.map(({ kind, was, now, edit, followed }) => ({ kind, was, now, ...(edit === undefined ? {} : { edit }), ...(followed === undefined ? {} : { followed }) }));
/** The file's bytes as text, a character a byte. */
export const latin1 = (file: Uint8Array): string => new TextDecoder("latin1").decode(file);
