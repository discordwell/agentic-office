// An equation a save left with a figure the save changed everywhere else: a line whose figure the save replaced (the
// old one gone from it, a new one in it) took that figure out of the document's text, and an equation the save did not
// change still shows it. Said in the receipt to check, as the figure may be another quantity that happens to match.
// A figure here has two digits at least, so a lone 1 or 2 matches nothing.
import { equationForm } from "@agentic-office/contracts/marks";

const ANCHOR = /\{([0-9a-z]{6})\}/u;
/** Not a line's words: its anchors, look words in [ ] (not an escaped \[ or a link's words), its objects. */
const NOT_WORDS = /\{[0-9a-z]{6}\}\+?|(?<!\\)\[[^\]\n]*\](?!\()|⟦[^⟧]*⟧/gu;
const EQUATION = /⟦equation [^⟧]*⟧/gu;
const FIGURE = /\d+(?:[.,]\d+)*/gu;

const isBody = (path: string): boolean => path === "body.md" || path.startsWith("body/");

/** The figures in a text. */
const numbers = (text: string): Set<string> =>
  new Set(
    [...text.matchAll(FIGURE)].map((m) => m[0]).filter((f) => f.replace(/\D/gu, "").length >= 2),
  );
/** The figures a line's words show. */
const figures = (line: string): Set<string> => numbers(line.replace(NOT_WORDS, " "));

/** The body's lines by the anchor each opens with, and every line with where it is. */
function linesOf(files: ReadonlyMap<string, string>) {
  const by = new Map<string, string>();
  const all: { readonly at: string; readonly text: string }[] = [];
  for (const [path, text] of files) {
    if (!isBody(path)) continue;
    text.split("\n").forEach((line, k) => {
      if (/^\s*↳/u.test(line)) return;
      const anchor = ANCHOR.exec(line)?.[1];
      if (anchor !== undefined && !by.has(anchor)) by.set(anchor, line);
      all.push({ at: `${path} line ${k + 1}`, text: line });
    });
  }
  return { by, all };
}

/** The receipt's words for each equation the save left showing a figure it replaced in the text; none when none. */
export function staleEquations(
  base: ReadonlyMap<string, string>,
  now: ReadonlyMap<string, string>,
): string[] {
  const was = linesOf(base);
  const is = linesOf(now);
  const replaced = new Set<string>();
  for (const [anchor, line] of is.by) {
    const old = was.by.get(anchor);
    if (old === undefined || old === line) continue;
    const [before, after] = [figures(old), figures(line)];
    if (![...after].some((f) => !before.has(f))) continue;
    for (const f of before) if (!after.has(f)) replaced.add(f);
  }
  const left = new Set(is.all.flatMap((l) => [...figures(l.text)]));
  const gone = [...replaced].filter((f) => !left.has(f));
  if (gone.length === 0) return [];
  const had = new Set(was.all.flatMap((l) => [...l.text.matchAll(EQUATION)].map((m) => m[0])));
  const hits = is.all.flatMap(({ at, text }) =>
    [...text.matchAll(EQUATION)].flatMap((m) => {
      const shown = numbers(equationForm(m[0]) ?? "");
      const stale = had.has(m[0]) ? gone.filter((f) => shown.has(f)) : [];
      return stale.length === 0 ? [] : [`${at} shows ${stale.join(", ")}`];
    }),
  );
  if (hits.length === 0) return [];
  return [
    `Equations this save left as they were still show a figure it replaced in the text: ${hits.join("; ")}. Write the new figure there too where it is the same quantity.`,
  ];
}
