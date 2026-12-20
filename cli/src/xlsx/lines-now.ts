// A line not written of format.md or names.md when the save laid the file out anew: the receipt numbers each line as
// the agent wrote the file, and the file laid out anew holds that line no more, so its number names another line there,
// or none, and a look's words alone name no cells. The receipt quotes it whole, with the sheet whose `## ` line it was
// under, so the agent can write it again. A sheet's file keeps such a line, or the receipt names its cell and value.

/** The agent's files as the save read them, and the folder's after it, by path; and the paths kept as written. */
export interface Folders {
  readonly wrote: ReadonlyMap<string, string | null>;
  readonly now: (path: string) => string | undefined;
  readonly kept: ReadonlySet<string>;
}

/** A file's lines, each with the `## Sheet` line it is under in format.md or names.md: an address alone names no sheet. */
function placed(text: string): { readonly text: string; readonly under: string | null }[] {
  let under: string | null = null;
  return text
    .replace(/\n$/u, "")
    .split("\n")
    .map((l) => {
      const here = { text: l, under };
      if (/^## [^:]+$/u.test(l)) under = l;
      return here;
    });
}

/**
 * "as you wrote it, under ## Sheet2: B1: like Sheet9!B5", for line `line` of a file the save laid out anew without it;
 * null where the folder holds the line still, word for word under the same sheet, or keeps the file as written.
 */
export function goneLine(f: Folders, file: string, line: number): string | null {
  const [wrote, now] = [f.wrote.get(file), f.now(file)];
  if (file.startsWith("sheets/") || wrote == null || now === undefined || f.kept.has(file)) return null;
  const mine = placed(wrote)[line - 1];
  if (mine === undefined || mine.text.trim() === "") return null;
  if (placed(now).some((l) => l.text === mine.text && l.under === mine.under)) return null;
  return `as you wrote it${mine.under === null ? "" : `, under ${mine.under}`}: ${mine.text.trim()}`;
}
