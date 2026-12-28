// What the tests of a deck's edits ask of read and change, and how they say what came of them.
import { expect } from "vitest";
import { change, compare, read, type ChangeOptions, type DeckChanged, type DeckEdit, type DeckLine, type DeckReading } from "../index.ts";
import { partsOf } from "./deck.ts";

export const BY: ChangeOptions = { author: "Ann Teal" };

export async function reading(file: Uint8Array): Promise<DeckReading> {
  const r = await read(file);
  if (!r.ok || r.format !== "deck") throw new Error(JSON.stringify(r));
  return r;
}
/** The line whose text holds these words. */
export async function lineWith(file: Uint8Array, words: string): Promise<DeckLine> {
  const l = (await reading(file)).lines.find((x) => x.text.includes(words));
  if (l === undefined) throw new Error(`no line holds ${words}`);
  return l;
}
export async function changed(file: Uint8Array, edits: readonly DeckEdit[], more: Partial<ChangeOptions> = {}): Promise<DeckChanged> {
  const r = await change(file, edits, { ...BY, ...more });
  if (!r.ok || r.format !== "deck") throw new Error(JSON.stringify(r));
  // Whatever the edits, compare gives the same list of the two files, but for which edit made a change.
  expect(r.changes.map(({ edit: _, followed: __, ...c }) => c)).toEqual(await told(file, r.file));
  return r;
}
export const refusal: (file: Uint8Array, edits: readonly DeckEdit[]) => Promise<unknown> = async (file, edits) => {
  const r = await change(file, edits, BY);
  return r.ok ? "written" : r.refused;
};
export const said: (done: DeckChanged) => unknown[] = ({ changes }) => changes.map(({ kind, slide, was, now, edit, followed }) => ({ kind, slide, was, now, ...(edit === undefined ? { followed } : { edit }) }));
/** The parts that differ, by name. */
export function differing(a: Uint8Array, b: Uint8Array): string[] {
  const [x, y] = [partsOf(a), partsOf(b)];
  return [...new Set([...x.keys(), ...y.keys()])].filter((p) => x.get(p) !== y.get(p)).sort();
}
/** The texts of a slide's lines. */
export const textsOn: (file: Uint8Array, slide: number) => Promise<string[]> = async (file, slide) => (await reading(file)).lines.filter((l) => l.slide === slide).map((l) => l.text);

/** What compare tells of two files, which is what change told of the edits that made the one of the other. */
export async function told(old: Uint8Array, now: Uint8Array): Promise<unknown[]> {
  const r = await compare(old, now);
  if (!r.ok) throw new Error(JSON.stringify(r));
  return [...r.changes];
}
