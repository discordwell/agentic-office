// Icon names for a word or words. An exact name (or an older name Lucide still answers to) comes first. The rest rank
// by what of the query an icon holds: a word of its name 3, of an older name 1, of one of its first two tags 3, of a
// later tag 1. Lucide lists the tags that say what an icon is first ("alert" and "warning" lead the warning
// triangle's). Ties go to the shorter name, then to the earlier tag, then by name.
import { iconIndex } from "./data.ts";

/** How many of an icon's first tags count as its name does. */
const LEADING_TAGS = 2;
/** How many other icons resolveIcon offers beside the one it chose. */
const RUNNERS_UP = 4;

interface Entry {
  readonly name: string;
  readonly parts: ReadonlySet<string>;
  readonly older: ReadonlySet<string>;
  /** Each tag's words, in Lucide's order. */
  readonly tags: readonly ReadonlySet<string>[];
  readonly length: number;
}

/** A word with a plural s taken off, so "languages" meets "language" and "dollars" "dollar". */
const stem = (w: string): string =>
  w.length > 3 && w.endsWith("s") && !w.endsWith("ss") ? w.slice(0, -1) : w;
const split = (text: string): string[] =>
  text
    .toLowerCase()
    .split(/[^a-z0-9]+/u)
    .filter((w) => w !== "");
const wordsOf = (text: string): string[] => split(text).map(stem);
/** "ShieldCheck", as lucide-react names a component, read as "Shield Check". */
const spaced = (text: string): string => text.replace(/([a-z0-9])([A-Z])/gu, "$1 $2");

let built: readonly Entry[] | null = null;
function entries(): readonly Entry[] {
  const { rows, olderNames } = iconIndex();
  return (built ??= rows.map((row) => ({
    name: row.name,
    parts: new Set(wordsOf(row.name)),
    older: new Set((olderNames.get(row.name) ?? []).flatMap((n) => wordsOf(n))),
    tags: row.tags.split(", ").map((tag) => new Set(wordsOf(tag))),
    length: row.name.split("-").length,
  })));
}

interface Ranked {
  readonly entry: Entry;
  readonly exact: boolean;
  readonly score: number;
  readonly tagAt: number;
}

function rank(entry: Entry, words: readonly string[], exact: string | undefined): Ranked {
  let score = 0;
  let tagAt = 0;
  for (const w of words) {
    score += entry.parts.has(w) ? 3 : entry.older.has(w) ? 1 : 0;
    const i = entry.tags.findIndex((tag) => tag.has(w));
    if (i < 0) continue;
    score += i < LEADING_TAGS ? 3 : 1;
    tagAt += i;
  }
  return { entry, exact: entry.name === exact, score, tagAt };
}

const order = (a: Ranked, b: Ranked): number =>
  Number(b.exact) - Number(a.exact) ||
  b.score - a.score ||
  a.entry.length - b.entry.length ||
  a.tagAt - b.tagAt ||
  (a.entry.name < b.entry.name ? -1 : 1);

/** The icon a query spells exactly, as a name or an older name: "Shield check", "shield_check", "ShieldCheck". */
function exactIcon(query: string): string | undefined {
  const { byName } = iconIndex();
  for (const text of [query, spaced(query)]) {
    const row = byName.get(split(text).join("-"));
    if (row !== undefined) return row.name;
  }
  return undefined;
}

/** Icon names best matching a word or words, best first: exact name, name parts, then tags; at most `limit`. */
export function findIcons(query: string, limit: number): readonly string[] {
  const words = [...new Set([...wordsOf(query), ...wordsOf(spaced(query))])];
  if (words.length === 0) return [];
  const exact = exactIcon(query);
  return entries()
    .map((entry) => rank(entry, words, exact))
    .filter((r) => r.exact || r.score > 0)
    .sort(order)
    .slice(0, Math.max(0, limit))
    .map((r) => r.entry.name);
}

/** The icon a model's word names: the exact name, else the best match, with the runners-up; null if nothing matches. */
export function resolveIcon(
  word: string,
): { readonly name: string; readonly exact: boolean; readonly others: readonly string[] } | null {
  const [name, ...others] = findIcons(word, 1 + RUNNERS_UP);
  if (name === undefined) return null;
  return { name, exact: exactIcon(word) === name, others };
}
