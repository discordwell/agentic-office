// A name Word does not keep for a bookmark, told by what is wrong with it, with a name like it that Word keeps.
import { BOOKMARK_NAME, BOOKMARK_NAME_RULE } from "@agentic-office/types";
import type { InputIssue } from "./refusal-fields.ts";

/** The most characters a bookmark's name has (BOOKMARK_NAME). */
const MOST = 40;
const SIGNS = /[^\p{L}\p{Nd}_]/gu;

const signOf = (s: string): string => (/^\s$/u.test(s) ? "a space" : `"${s}"`);

/** What is wrong with the name, one clause for each fault. */
function faultsOf(name: string): string {
  if (name === "") return "is empty";
  const signs = [...new Set(Array.from(name.matchAll(SIGNS), ([s]) => signOf(s)))];
  const [first = ""] = name;
  const count = [...name].length;
  return [
    ...(signs.length === 0 ? [] : [`has ${signs.join(" and ")} in it`]),
    ...(/^[\p{Nd}_]/u.test(first) ? [`starts with "${first}"`] : []),
    ...(count > MOST ? [`is ${count} characters long`] : []),
  ].join(" and ");
}

/** The name with "_" for each run of signs Word drops, a letter first, and at most `most` characters. */
function kept(name: string, most: number = MOST): string {
  const words = name.replace(/[^\p{L}\p{Nd}]+/gu, "_").replace(/^_+/u, "");
  const lead = /^\p{L}/u.test(words) ? words : `b_${words}`;
  return [...lead].slice(0, most).join("").replace(/_+$/u, "");
}

/** `kept`, with a number after it where a name of `taken` is the same but for its case. */
export function freeBookmarkName(name: string, taken: readonly string[]): string {
  const has = new Set(taken.map((t) => t.toLowerCase()));
  let free = kept(name);
  for (let n = 2; has.has(free.toLowerCase()); n++) free = `${kept(name, MOST - `_${n}`.length)}_${n}`;
  return free;
}

/** The same in one line, as the operation's schema tells it. */
export function bookmarkNameSaid(name: string): string {
  const f = bookmarkNameFault(name);
  return f === null ? BOOKMARK_NAME_RULE : `${f.problem}: write ${f.expected}, such as ${f.didYouMean}`;
}

/** What a bookmark's name is told where Word does not keep it; null for one it does. */
export function bookmarkNameFault(name: string): Omit<InputIssue, "path"> | null {
  if (BOOKMARK_NAME.test(name)) return null;
  return {
    problem: `the bookmark name "${name}" ${faultsOf(name)}`,
    expected: BOOKMARK_NAME_RULE,
    didYouMean: freeBookmarkName(name, []),
  };
}
