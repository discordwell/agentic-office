// Bold and italic typed on a line or a cell of a slide's words the way a look is typed elsewhere, `[bold] Net the beds`,
// `Net the beds [italic]` or, after words the folder showed, `Net the beds · bold`: they are the marks round those
// words, `**Net the beds**`. A look no words of a slide have is refused with where it goes (typed-look.ts).
import { bracketedLook, looksAfter, markedAs } from "@agentic-office/service/ao/deck";
import type { Noted } from "./change.ts";
import type { DeckBase } from "./folder.ts";

/** A line under a piece's, or a list's at the left edge, by what stands before its words; the looks of a `- [bold] x` too. */
const LINE = /^(\s+(?:\{[0-9a-z]+\} )?|(?=[-•] ))(\[[^\]]+\] )?((?:[•◦▪–-] |\d{1,3}[.)] )?)(.*)$/u;
const CELL = /^(\s*(?:\{[0-9a-z]+\} )?)(.*?)(\s*)$/u;
const ANCHOR = /\{([0-9a-z]+)\}/u;
/** A line of a piece's own, a warning's or an alt text's, which holds no words of a slide by themselves. */
const OWN = / · x [\d.]|^\s*(?:⚑|alt:|#)/u;

/** The words the folder showed after each anchor, with no bullet. */
const wordsHeld = (text: string): ReadonlyMap<string, string> =>
  new Map([...text.matchAll(/\{([0-9a-z]+)\} (?:[•◦▪–] )?([^|\n]*?) ?(?=\||$)/gmu)].map((m) => [m[1] ?? "", m[2] ?? ""]));

/** `words` with the marks a look typed beside them asks for; null where none is, or one that is no mark. */
function withMarks(words: string, was: string | undefined): { readonly typed: string; readonly words: string } | null {
  const look = bracketedLook(words);
  if (look !== null && was?.includes(look.typed) !== true) {
    const as = markedAs(words.replace(look.typed, "").trim(), look.facts);
    return as === null ? null : { typed: look.typed, words: as };
  }
  const after = was !== undefined && was !== "" && words.startsWith(`${was} · `) ? words.slice(was.length) : null;
  const as = after === null ? null : markedAs(was ?? "", looksAfter(after.slice(3)) ?? []);
  return after === null || as === null ? null : { typed: after.trim(), words: as };
}

export function looksRead(base: DeckBase, files: ReadonlyMap<string, string>): { readonly files: ReadonlyMap<string, string>; readonly noted: readonly Noted[] } {
  const out = new Map(files);
  const noted: Noted[] = [];
  for (const [file, text] of files) {
    const before = base.files[file] ?? "";
    if (!file.startsWith("slides/") || text === before) continue;
    const laid = new Set(before.split("\n"));
    const held = wordsHeld(before);
    const read: { readonly line: number; readonly typed: string }[] = [];
    const lines = text.split("\n").map((l, k) => {
      if (laid.has(l) || OWN.test(l)) return l;
      const one = (lead: string, words: string): string => {
        const as = withMarks(words, held.get(ANCHOR.exec(lead)?.[1] ?? ""));
        if (as !== null) read.push({ line: k + 1, typed: as.typed });
        return `${lead}${as?.words ?? words}`;
      };
      if (/^\s*\|/u.test(l))
        return l.split(/(?<!\\)\|/u).map((c) => c.replace(CELL, (_, lead: string, words: string, end: string) => `${one(lead, words)}${end}`)).join("|");
      return l.replace(LINE, (_, lead: string, look: string | undefined, bullet: string, words: string) => {
        const said = one(`${lead}${bullet}`, `${look ?? ""}${words}`);
        return said;
      });
    });
    const [first] = read;
    if (first === undefined) continue;
    out.set(file, lines.join("\n"));
    const more = read.length === 1 ? "" : `, and ${read.length === 2 ? "one other" : `${read.length - 1} others`} so`;
    noted.push({ at: { file, line: first.line }, note: `\`${first.typed}\` is read as the marks of its words${more}: \`**bold**\`, \`*italic*\`` });
  }
  return { files: out, noted };
}
