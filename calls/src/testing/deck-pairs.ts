// Two versions of a small deck, as two hands leave them, and what join and compare say of them.
import { compare, join, type JoinOptions } from "../index.ts";
import type { DeckChange, DeckJoined } from "../deck/types.ts";
import { bullets, deck, rewritten, shape, table, title, type Slide } from "./decks.ts";

export const BY: JoinOptions = { author: "Ann Teal" };
export async function joined(base: Uint8Array, theirs: Uint8Array, now: Uint8Array, more: Partial<JoinOptions> = {}): Promise<DeckJoined> {
  const r = await join({ base, theirs, now }, { ...BY, ...more });
  if (!r.ok || r.format !== "deck") throw new Error(JSON.stringify(r));
  return r;
}
export async function changes(old: Uint8Array, now: Uint8Array): Promise<readonly DeckChange[]> {
  const r = await compare(old, now);
  if (!r.ok || r.format !== "deck") throw new Error(JSON.stringify(r));
  return r.changes;
}
export const told = (cs: readonly DeckChange[]): string[] => cs.map((c) => `${c.kind} ${c.what ?? `${c.was ?? "-"} → ${c.now ?? "-"}`}`);

export const SLIDES: readonly Slide[] = [
  { id: 256, shapes: title("Boat club") + bullets("Fees rise by 3% for all of the boats", "The slip stays free", "Keys hang in the shed") + shape({ id: 5, at: [1, 5, 3, 1], words: ["Ask at the gate"] }) },
  { id: 257, shapes: title("Fees") + table(4, [["Boat", "Fee"], ["Gig", "120"], ["Skiff", "80"]]) },
  { id: 258, shapes: title("Berths") + bullets("North pier") },
];
export const club: Uint8Array = deck(SLIDES);
export const SLIDE = (n: number): string => `/ppt/slides/slide${n}.xml`;
export const said = (file: Uint8Array, n: number, was: string, now: string): Uint8Array => rewritten(file, SLIDE(n), (xml) => xml.replace(was, now));
