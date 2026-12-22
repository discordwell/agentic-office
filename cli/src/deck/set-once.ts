// A piece has one line of each thing a line under it sets, a chart's title, legend, sizes or number format, an alt text:
// of two that say otherwise the parser reads the last. The answer names each line that one took the place of, which
// would go from the folder without a word.
import { allPieces, parseSlide, type PieceNode } from "@agentic-office/service/ao/deck";
import type { Noted } from "./change.ts";
import { knownOf, type DeckBase } from "./folder.ts";
import { keyOf } from "./kept-key.ts";

/** What a line sets that its piece has one of; null for words, a series and a data label. */
function oneOf(p: PieceNode, l: string): string | null {
  const key = keyOf(l);
  if (key === null || /^(?:series|label) "/u.test(key)) return null;
  return p.chart !== null || key.startsWith("alt") ? key : null;
}

/** The line as a person writes it: `legend:`, or `stacked`, which has no value. */
const formOf = (key: string): string => (key === "stacked" ? "`stacked`" : `\`${key}:\``);

const EMPTY = /^(?:title|alt|alt title):$/u;
const depthOf = (l: string): number => l.length - l.trimStart().length;

/** The lines right under piece `p`, of its file's `lines`, that a later one takes the place of. */
function overIn(p: PieceNode, lines: readonly string[]): { readonly line: number; readonly by: number; readonly key: string }[] {
  const block = lines.slice(p.line, p.last);
  const under = Math.min(...block.filter((l) => l.trim() !== "").map(depthOf));
  const last = new Map<string, { readonly text: string; readonly line: number }>();
  return block.flatMap((l, i) => {
    const key = depthOf(l) === under ? oneOf(p, l) : null;
    if (key === null) return [];
    const [was, now] = [last.get(key), { text: l.trim(), line: p.line + i + 1 }];
    // The empty line the folder shows of a title or an alt text gives way to one with words.
    if (was !== undefined && EMPTY.test(now.text)) return [];
    last.set(key, now);
    return was === undefined || EMPTY.test(was.text) || was.text === now.text ? [] : [{ key, line: was.line, by: now.line }];
  });
}

export function setOnce(base: DeckBase, files: ReadonlyMap<string, string>): Noted[] {
  return [...files].flatMap(([file, text]) => {
    if (!file.startsWith("slides/") || text === base.files[file]) return [];
    const lines = text.split("\n");
    return allPieces(parseSlide(text, knownOf(base), base.layouts).pieces)
      .flatMap((p) => overIn(p, lines))
      .map(({ key, line, by }) => ({
        at: { file, line },
        note: `a ${key.startsWith("alt") ? "piece" : "chart"} has one ${formOf(key)} line, and line ${by} is another: that one is read, this one is not written`,
      }));
  });
}
