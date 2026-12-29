// The calls as the tests of PDFs make them: by one author at one time, and what they give read back.
import { inflateSync } from "node:zlib";
import { change, join, read, type ChangeOptions, type JoinOptions, type PdfChange, type PdfChanged, type PdfEdit, type PdfJoined, type PdfLine, type PdfReading, type ReadOptions, type Refusal } from "../../index.ts";

export const NOW: Date = new Date("2027-03-02T09:00:00Z");
const BY: ChangeOptions = { author: "Ann Teal", now: NOW };

export async function reading(file: Uint8Array, options: ReadOptions = {}): Promise<PdfReading> {
  const r = await read(file, options);
  if (!r.ok || r.format !== "pdf") throw new Error(JSON.stringify(r));
  return r;
}
export const part = <P extends PdfLine["part"]>({ lines }: PdfReading, p: P): Extract<PdfLine, { part: P }>[] =>
  lines.filter((l): l is Extract<PdfLine, { part: P }> => l.part === p);

export const texts = async (file: Uint8Array): Promise<string[]> => part(await reading(file), "words").map((l) => l.text);
export const values = async (file: Uint8Array): Promise<unknown[]> => part(await reading(file), "fields").map((f) => f.value);
/** What the marks of a file say. */
export const noted = async (file: Uint8Array): Promise<(string | null)[]> => part(await reading(file), "marks").map((m) => m.words);
/** The line of the printed words that have these in them. */
export const lineOf = async (file: Uint8Array, words: string): Promise<string> => part(await reading(file), "words").find((l) => l.text.includes(words))?.line ?? "";

export async function changed(file: Uint8Array, edits: readonly PdfEdit[], more: Partial<ChangeOptions> = {}): Promise<PdfChanged> {
  const r = await change(file, edits, { ...BY, ...more });
  if (!r.ok || r.format !== "pdf") throw new Error(JSON.stringify(r));
  return r;
}
export async function joined(files: Parameters<typeof join>[0], more: Partial<JoinOptions> = {}): Promise<PdfJoined> {
  const r = await join(files, { ...BY, ...more });
  if (!r.ok || r.format !== "pdf") throw new Error(JSON.stringify(r));
  return r;
}
/** All that an answer says, but for the file in it. */
export const allSaid = (r: object): string => JSON.stringify(r, (key, value: unknown) => (key === "file" ? undefined : value));
export async function refused(file: Uint8Array, edits: readonly PdfEdit[], more: Partial<ChangeOptions> = {}): Promise<readonly Refusal[]> {
  const r = await change(file, edits, { ...BY, ...more });
  if (r.ok) throw new Error(JSON.stringify(r.changes));
  return r.refused;
}
export const said = (changes: readonly PdfChange[]): unknown[] =>
  changes.map(({ kind, was, now, edit, followed }) => ({ kind, was, now, ...(edit === undefined ? {} : { edit }), ...(followed === undefined ? {} : { followed }) }));
/** The file's bytes as text, a character a byte. */
export const latin1 = (file: Uint8Array): string => new TextDecoder("latin1").decode(file);
/** All that a file holds as text, its packed streams unpacked, and the strings of its text joined. */
export function everything(file: Uint8Array): string {
  const text = latin1(file);
  const packed = [...text.matchAll(/stream\r?\n/gu)].flatMap((m) => {
    if (text.slice(m.index - 3, m.index) === "end") return [];
    try {
      return [latin1(inflateSync(file.subarray(m.index + m[0].length)))];
    } catch {
      return [];
    }
  });
  const whole = [text, ...packed].join("\n");
  const hex = [...whole.matchAll(/<([0-9a-f]{2,})>/giu)].map((m) => (m[1] ?? "").replace(/../gu, (h) => String.fromCharCode(Number.parseInt(h, 16)))).join("");
  return `${whole}\n${hex}`;
}
