// The two calls as the tests of Word files make them: by one author at one time, and what they give read back.
import { change, compare, read, type Change, type ChangeOptions, type Edit, type ReadOptions, type Refused, type WordChanged, type WordCompared, type WordLine, type WordReading } from "../index.ts";

export const NOW: Date = new Date("2027-03-02T09:00:00Z");
export const BY: ChangeOptions = { author: "Ann Teal", now: NOW };

export async function reading(file: Uint8Array, options: ReadOptions = {}): Promise<WordReading> {
  const r = await read(file, options);
  if (!r.ok) throw new Error(JSON.stringify(r.refused));
  if (r.format !== "word") throw new Error(`read as a ${r.format}`);
  return r;
}
export const linesOf = async (file: Uint8Array): Promise<readonly WordLine[]> => (await reading(file)).lines;
export const texts = async (file: Uint8Array): Promise<string[]> => (await linesOf(file)).map((l) => l.text);
/** The name of the line whose text holds these words. */
export async function named(file: Uint8Array, words: string): Promise<string> {
  const line = (await linesOf(file)).find((l) => l.text.includes(words))?.line;
  if (line === undefined) throw new Error(`no line holds ${words}`);
  return line;
}
export async function changed(file: Uint8Array, edits: readonly Edit[], more: Partial<ChangeOptions> = {}): Promise<WordChanged> {
  const r = await change(file, edits, { ...BY, ...more });
  if (!r.ok) throw new Error(JSON.stringify(r.refused));
  if (r.format !== "word") throw new Error(`changed as a ${r.format}`);
  return r;
}
export async function compared(old: Uint8Array, now: Uint8Array): Promise<WordCompared> {
  const r = await compare(old, now);
  if (!r.ok) throw new Error(JSON.stringify(r.refused));
  if (r.format !== "word") throw new Error(`compared as a ${r.format}`);
  return r;
}
export async function refused(file: Uint8Array, edits: readonly Edit[], more: Partial<ChangeOptions> = {}): Promise<Refused> {
  const r = await change(file, edits, { ...BY, ...more });
  if (r.ok) throw new Error(JSON.stringify(r.changes));
  return r;
}
export const said = (changes: readonly Change[]): unknown[] =>
  changes.map(({ kind, was, now, edit, followed }) => ({ kind, was, now, edit, followed }));

/** The ids of every tracked change left in the file, each once, in the order of the lines. */
export const pendingIn = async (file: Uint8Array): Promise<string[]> => [
  ...new Set((await linesOf(file)).flatMap((l) => l.pending.map((p) => p.id))),
];
/** The file with every tracked change in it accepted or rejected. */
export async function decided(file: Uint8Array, how: "accept" | "reject"): Promise<Uint8Array> {
  const edits = (await pendingIn(file)).map((id): Edit => (how === "accept" ? { accept: id } : { reject: id }));
  return (await changed(file, edits)).file;
}
