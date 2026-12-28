// What the masters and layouts draw on many slides: the lines of the folder's master.md, and edits of them.
import { MASTER_MD } from "@agentic-office/deck/master-text";
import type { FiledLayout } from "@agentic-office/deck/laid-out";
import { oneLine, wordsAt } from "@agentic-office/service/ao/deck";
import type { Box } from "../types.ts";
import type { DeckMasterLine } from "./types.ts";

export { MASTER_MD };

const NAMED = /^\{([a-z0-9]+)\} (.*)$/u;
const PLACE = / · x (\S+) y (\S+) w ([\d.]+) h ([\d.]+)/u;
const POINTS = 72;

/** Each of them, as its line in the folder says it. */
export function masterLines({ masters, files }: FiledLayout): DeckMasterLine[] {
  const drawn = new Map(masters.words.map((w) => [w.anchor, w.slides] as const));
  for (const b of masters.used) for (const p of [...masters.shared, ...b.pieces]) drawn.set(p.anchor, [...new Set([...(drawn.get(p.anchor) ?? []), ...b.draws])].sort((x, y) => x - y));
  for (const p of masters.pictures) drawn.set(p.anchor, p.slides);
  return (files.get(MASTER_MD)?.text ?? "").split("\n").flatMap((l): DeckMasterLine[] => {
    const [, line, text] = NAMED.exec(l) ?? [];
    if (line === undefined || text === undefined) return [];
    const words = wordsIn(text);
    const at = PLACE.exec(text)?.slice(1).map((n) => Number(n) * POINTS);
    return [{ line, text, words: words === null ? null : words.replaceAll("↵", "\n"), box: at === undefined ? null : (at as unknown as Box), slides: drawn.get(line) ?? [] }];
  });
}

/** The words behind a line's `: `; null for a line that has none. */
const wordsIn = (text: string): string | null => (/^words on /u.test(text) ? (/^words on (?:[^":]|"[^"]*")*: ?(.*)$/u.exec(text)?.[1] ?? "") : wordsAt(text) < 0 ? null : text.slice(wordsAt(text) + 2));

/** Where they begin. */
export const wordsStart = (text: string): number => text.length - (wordsIn(text)?.length ?? 0);

/** A line of master.md with other words, a line break in them a sign. */
export function withMasterWords(line: string, words: string): string {
  const [, name = "", text = ""] = NAMED.exec(line) ?? [];
  const own = wordsIn(text);
  const head = own === null || own === "" ? text.replace(/: ?$/u, "") : text.slice(0, text.length - own.length).replace(/: ?$/u, "");
  return `{${name}} ${head}: ${oneLine(words.replace(/\r\n?/gu, "\n"))}`;
}
