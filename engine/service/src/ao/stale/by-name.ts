// A part that a text names by its heading, 'see "Mooring"' or "the section Mooring", once a save gave the heading other
// words or took it out. Certain where no other heading has that name.
import type { Place } from "./places.ts";

export interface Unnamed {
  readonly place: Place;
  readonly at: number;
  /** The name as the text gives it, and what the heading says now, null where it is gone. */
  readonly name: string;
  readonly now: string | null;
}

const bare = (text: string): string => text.replace(/\s+/gu, " ").trim().replace(/^(?:\d+(?:\.\d+)*[.)]?|\p{Lu}[.)])\s+/u, "").replace(/[.:]$/u, "");
/** Letters from which on a heading's words are a name. */
const LONG = 4;
const PARTS = String.raw`(?:section|part|chapter|heading|headed|slide|sheet|tab|annex|appendix|abschnitt|kapitel|teil|section|chapitre|partie|sección|capítulo|capitolo|sezione|hoofdstuk|paragraaf|rozdział)`;
/** Words that lead to a part of the text. */
const LEADS = new RegExp(String.raw`(?<!\p{L})(?:see|under|above|below|siehe|unter|voir|véase|zie|${PARTS})(?!\p{L})`, "iu");
const escaped = (t: string): string => t.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&");

/** Where a text that leads to a part names it so, -1 where it does not. */
function namedAt(text: string, name: string): number {
  const quoted = new RegExp(String.raw`["“„«‘'](${escaped(name)})[.,]?["”“»’']`, "diu").exec(text);
  if (quoted !== null) return quoted.indices?.[1]?.[0] ?? -1;
  if (!/^\p{Lu}/u.test(name)) return -1;
  const said = new RegExp(String.raw`(?<!\p{L})${PARTS} (?:called |named |on |titled |entitled )?(${escaped(name)})(?![\p{L}\p{N}])|(?<!\p{L})[Tt]he (${escaped(name)}) (?:section|chapter|part|slide|sheet|tab)(?!\p{L})`, "du").exec(text);
  return said === null ? -1 : ((said.indices?.[1] ?? said.indices?.[2])?.[0] ?? -1);
}

export function unnamedIn(before: readonly Place[], after: readonly Place[]): Unnamed[] {
  const isHead = (p: Place): boolean => p.kind === "head" && p.cells === undefined;
  const now = new Map(after.map((p) => [p.id, p]));
  const names = new Set(after.filter(isHead).map((p) => bare(p.text).toLowerCase()));
  const changed = before.filter(isHead).flatMap((p) => {
    const [name, is] = [bare(p.text), now.get(p.id)];
    return name.length < LONG || names.has(name.toLowerCase()) ? [] : [{ id: p.id, name, now: is === undefined ? null : bare(is.text) }];
  });
  if (changed.length === 0) return [];
  const olds = new Map(before.map((p) => [p.id, p]));
  return after.flatMap((place): Unnamed[] => {
    const was = olds.get(place.id);
    if (was === undefined || place.kind === "unseen" || !LEADS.test(place.text) || !LEADS.test(was.text)) return [];
    const text = place.text.toLowerCase();
    return changed.flatMap(({ id, name, now: is }): Unnamed[] => {
      const at = id === place.id || !text.includes(name.toLowerCase()) || namedAt(was.text, name) < 0 ? -1 : namedAt(place.text, name);
      return at < 0 ? [] : [{ place, at, name, now: is }];
    });
  });
}
