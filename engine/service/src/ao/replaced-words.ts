// The words a save replaced in the lines it wrote, that another place of the file may still hold: a property
// (stale-properties.ts), or a text box a save cannot write (stale-boxes.ts). The words count when they are a whole
// replaced stretch that names something: they hold a digit (a date, a year) or a capital (a name), and four letters or
// digits at least; never a lowercase word or a short number, so a typo fixed, "the" for "a" or "2" for "3" says
// nothing. A place holds them when it has them as whole words, in the same case.
import type { SaveReport } from "@agentic-office/contracts/folder";
import { replaced } from "../folder/results/excerpts.ts";

const ANCHOR = /^\{([0-9a-z]{6})\}\+?/u;
/** Not a line's words: its anchors, look words in [ ] (not an escaped \[ or a link's words), its objects. */
export const NOT_WORDS: RegExp = /\{[0-9a-z]{6}\}\+?|(?<!\\)\[[^\]\n]*\](?!\()|⟦[^⟧]*⟧/gu;
const isText = (path: string): boolean =>
  path === "body.md" || path.startsWith("body/") || path === "header-footer.md";

/** Each block's words by its anchor, its lines joined, and the line it starts on. */
function blocksOf(files: ReadonlyMap<string, string>): Map<string, { at: string; text: string }> {
  const out = new Map<string, { at: string; text: string }>();
  for (const [path, text] of files) {
    if (!isText(path)) continue;
    text.split("\n").forEach((line, k) => {
      const anchor = ANCHOR.exec(line)?.[1];
      if (anchor === undefined) return;
      const words = line.replace(NOT_WORDS, " ");
      const had = out.get(anchor);
      out.set(anchor, {
        at: had?.at ?? `${path} line ${k + 1}`,
        text: `${had?.text ?? ""} ${words}`,
      });
    });
  }
  return out;
}

/** Words that name something: a digit or a capital, and four letters or digits at least. */
export const names = (words: string): boolean =>
  /[\p{N}\p{Lu}]/u.test(words) && words.replace(/[^\p{L}\p{N}]/gu, "").length >= 4;

const escaped = (s: string): string => s.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&");
export const holds = (text: string, words: string): boolean =>
  new RegExp(`(?<![\\p{L}\\p{N}])${escaped(words)}(?![\\p{L}\\p{N}])`, "u").test(text);

export interface Taken {
  readonly words: string;
  /** The line it was replaced in, "body.md line 3". */
  readonly at: string;
}

/** The words this save replaced in each line it wrote. `base` and `now`: the folder as laid out and as saved. */
export function wordsTaken(
  base: ReadonlyMap<string, string>,
  now: ReadonlyMap<string, string>,
  report: Exclude<SaveReport, { outcome: "refused" }>,
): Taken[] {
  const written = new Set<string>(
    report.lines.flatMap((l) => (l.k === "text" ? [l.anchor] : [])),
  );
  const was = blocksOf(base);
  const taken: Taken[] = [];
  for (const [anchor, block] of blocksOf(now)) {
    const old = was.get(anchor);
    if (old === undefined || old.text === block.text || !written.has(anchor)) continue;
    for (const r of replaced(old.text, block.text))
      if (r.now !== "" && names(r.was)) taken.push({ words: r.was, at: block.at });
  }
  return taken;
}
