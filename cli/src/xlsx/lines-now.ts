// A line not written of format.md or names.md when the save laid the file out anew: the receipt numbers each line as
// the agent wrote the file, and the file laid out anew holds that line no more, so its number names another line there,
// or none, and a look's words alone name no cells. The receipt quotes it whole, with the sheet whose `## ` line it was
// under, so the agent can write it again. A sheet's file keeps such a line, or the receipt names its cell and value.

import type { SheetEdit, SheetLayout } from "@agentic-office/service/ao/xlsx";

/** The agent's files as the save read them, and the folder's after it, by path; and the paths kept as written. */
export interface Folders {
  readonly wrote: ReadonlyMap<string, string | null>;
  /** A sheet's file as it was laid out before the save. */
  readonly laid: (path: string) => SheetLayout | undefined;
  readonly now: (path: string) => string | undefined;
  readonly kept: ReadonlySet<string>;
  /** The lines not written of each sheet's file, as the agent wrote it, that the folder holds no more. */
  readonly lost?: ReadonlyMap<string, ReadonlySet<number>>;
}

/** Line `line` of a sheet's file as the agent wrote it, where the folder holds it no more; null where it does. */
export function lostLine(f: Folders | undefined, file: string, line: number): string | null {
  if (f?.lost?.get(file)?.has(line) !== true) return null;
  return f.wrote.get(file)?.split("\n")[line - 1]?.trim() ?? null;
}

/** A file's lines, each with the `## Sheet` line it is under in format.md or names.md: an address alone names no sheet. */
function placed(text: string): Line[] {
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

interface Line {
  readonly text: string;
  readonly under: string | null;
}

/** The number of the line `text` has word for word under the same sheet; null where it has none. */
function numberIn(text: string, line: Line): number | null {
  const k = placed(text).findIndex((l) => l.text === line.text && l.under === line.under);
  return k < 0 ? null : k + 1;
}

/** ", now 12": the number format.md has for line `line` of the agent's, where the save laid it out anew around it. */
export function nowAt(f: Folders | undefined, file: string, line: number): string {
  const [wrote, now] = [f?.wrote.get(file), f?.now(file)];
  const mine = wrote == null ? undefined : placed(wrote)[line - 1];
  if (file !== "format.md" || mine === undefined || now === undefined) return "";
  if (now.split("\n")[line - 1] === mine.text) return "";
  const at = numberIn(now, mine);
  return at === null ? "" : `, now ${at}`;
}

/**
 * ", now 12, under ## Sheet2: B1: like Sheet9!B5", for a look's line of format.md that the folder keeps, as its words
 * alone name no cells; the sheet where the workbook has `many`. null for any other edit.
 */
export function lookLine(f: Folders | undefined, e: SheetEdit, many: boolean): string | null {
  const [first] = e.from.lines;
  if (e.kind !== "look" || e.from.gone === true || first === undefined || e.from.lines.length > 1) return null;
  const mine = placed(f?.wrote.get(e.from.file) ?? "")[first - 1];
  const text = mine?.text.trim() ?? "";
  if (text === "" || /^(?:widths|heights)/u.test(text)) return null;
  const under = many && mine?.under != null ? `, under ${mine.under}` : "";
  return `${nowAt(f, e.from.file, first)}${under}: ${text}`;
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
  return numberIn(now, mine) === null ? asWrote(mine) : null;
}

const asWrote = (mine: Line): string =>
  `as you wrote it${mine.under === null ? "" : `, under ${mine.under}`}: ${mine.text.trim()}`;

/**
 * Line `line` of a file of the folder but a sheet's, as the agent wrote it with the sheet it was under, and whether the
 * folder holds it now under that sheet, `named` as the save left it.
 */
export function placeNow(
  f: Folders,
  file: string,
  line: number,
  named: string | null,
): { readonly said: string; readonly held: boolean } {
  const mine = placed(f.wrote.get(file) ?? "")[line - 1] ?? { text: "", under: null };
  const under = mine.under === null || named === null ? mine.under : `## ${named}`;
  const held = placed(f.now(file) ?? "").some(
    (l) => l.text.trim() === mine.text.trim() && (l.under === under || l.under === mine.under),
  );
  return { said: asWrote(mine), held };
}
