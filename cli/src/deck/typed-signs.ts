// The signs of a text file that are no words of a slide's lines, taken off before the lines are compared: the spaces at a
// line's end, as Markdown ends one, and the control characters no slide can hold, one of which stopped the whole save. A
// vertical tab, as other programs give a slide's line break, and a line separator are the ↵ they stand for, and `- ` or
// `* ` after a line's anchor is the bullet the folder showed there, as on a new line. A line whose own words end in a
// space, or a deck that holds such a sign, keeps them.
import type { Noted } from "./change.ts";
import type { DeckBase } from "./folder.ts";

const BREAKS = /[\u000b\u2028\u2029]/gu;
const CONTROL = /[\u0000-\u0008\u000c\u000e-\u001f\ufffe\uffff]/gu;
const ANCHOR = /^\s*(?:notes )?\{([a-z0-9]+)\}/u;

/** A line under a piece's with its bullet, as the folder shows one, or as `- ` or `* ` types it. */
const BULLETED = /^(\s+\{([a-z0-9]+)\} )([•–—◦▪▫‣○●■□»›]) (?![-*] )/u;
const DASHED = /^(\s+\{([a-z0-9]+)\} )[-*] (?=\S)/u;

/** The line with no spaces at its end, but for the one after a colon with no words, as the folder shows an empty line. */
function ended(l: string, shown: ReadonlySet<string>): string {
  const bare = l.replace(/[ \t]+$/u, "");
  if (l === `${bare} ` && bare.endsWith(":")) return l;
  return shown.has(`${bare} `) ? `${bare} ` : bare;
}

const codeOf = (c: string): string => `U+${(c.codePointAt(0) ?? 0).toString(16).toUpperCase().padStart(4, "0")}`;

/** The agent's files with none of these signs in the lines it typed or changed. */
export function signsRead(base: DeckBase, files: ReadonlyMap<string, string>): { readonly files: ReadonlyMap<string, string>; readonly noted: readonly Noted[] } {
  const noted: Noted[] = [];
  const read = [...files].map(([file, text]) => {
    const was = base.files[file] ?? "";
    if (text === was) return [file, text] as const;
    const shown = new Set(was.split("\n"));
    const spaced = new Set([...shown].filter((l) => /\S[ \t]+$/u.test(l)).map((l) => ANCHOR.exec(l)?.[1]));
    const bullets = new Map([...shown].flatMap((l) => ((m) => (m === null ? [] : [[m[2] ?? "", m[3] ?? ""] as const]))(BULLETED.exec(l))));
    const breaks = was.search(BREAKS) < 0;
    const lines = text.split("\n").map((l, i) => {
      if (shown.has(l)) return l;
      const odd = [...new Set(l.match(CONTROL) ?? [])];
      if (odd.length > 0) noted.push({ at: { file, line: i + 1 }, note: `${odd.map(codeOf).join(" and ")}, which no slide can hold, left out of its words` });
      const words = (breaks ? l.replace(BREAKS, "↵") : l)
        .replace(CONTROL, "")
        .replace(DASHED, (all, head: string, of: string) => (bullets.has(of) ? `${head}${bullets.get(of) ?? ""} ` : all));
      const a = ANCHOR.exec(words)?.[1];
      return a !== undefined && spaced.has(a) ? words : ended(words, shown);
    });
    return [file, lines.join("\n")] as const;
  });
  return { files: new Map(read), noted };
}
