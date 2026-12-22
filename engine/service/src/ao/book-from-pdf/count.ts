// The count that proves a workbook made from a PDF whole: every word on the lines a table was read from is shown by
// its finished sheet, a heading the PDF draws again on each page once, or is a footnote's mark or a caption, which the receipt names.
import { DEFAULT_LIMITS, openPackage } from "../../core/opc/index.ts";
import { shownText } from "../../core/regions/index.ts";
import { readWorkbook } from "../../core/sml/index.ts";
import type { FoundTable } from "./found.ts";
import type { BookSheet } from "./sheets.ts";

export interface LostWords {
  readonly sheet: string;
  readonly page: number;
  readonly words: readonly string[];
}

/** Words as counted: letters and digits alone, a raised mark's as any, a date's ordinal and "Sept" as a format shows them. */
const counted = (text: string): string[] =>
  text
    .normalize("NFKC")
    .replace(/(\d)(?:st|nd|rd|th)\b/gu, "$1")
    .replace(/\bSept\b/gu, "Sep")
    .split(/\s+/u)
    .map((w) => w.replace(/[^\p{L}\p{N}]/gu, ""))
    .filter((w) => w !== "");

const letters = (words: readonly string[]): Map<string, number> => {
  const n = new Map<string, number>();
  for (const c of words.join("")) n.set(c, (n.get(c) ?? 0) + 1);
  return n;
};

/** Each sheet's text as a reader sees it in the finished file, by its place. */
function shownIn(file: Uint8Array): string[] {
  const opened = openPackage(file, DEFAULT_LIMITS, ["spreadsheet"]);
  const read = opened.ok ? readWorkbook(opened.doc) : null;
  if (read?.ok !== true) return [];
  return read.model.sheets.map((s) => s.cells.rowNumbers().flatMap((r) => s.cells.row(r).map((c) => shownText(c, read.model).shown)).join(" "));
}

/** The words of the tables' lines that their finished sheets do not show, by sheet. */
export function lostFrom(tables: readonly FoundTable[], sheets: readonly BookSheet[], file: Uint8Array): LostWords[] {
  const shown = shownIn(file);
  return tables.flatMap((t, k): LostWords[] => {
    const sheet = sheets[k];
    if (sheet === undefined) return [];
    const printed = counted([...t.lines].map((l) => l.text).join(" "));
    const held = counted([shown[k] ?? "", t.caption, ...sheet.marks.map((m) => m.said)].join(" "));
    // A heading may stand on every page of its table.
    const heads = counted(sheet.cells.flatMap((c) => (c.row < sheet.head ? Array.from({ length: t.last - t.page }, () => c.words) : [])).join(" "));
    const [asked, there, again] = [letters(printed), letters(held), letters(heads)];
    const short = [...asked].filter(([c, n]) => n > (there.get(c) ?? 0) + (again.get(c) ?? 0)).map(([c]) => c);
    if (short.length === 0) return [];
    const left = new Map<string, number>();
    for (const w of [...held, ...heads]) left.set(w, (left.get(w) ?? 0) + 1);
    const words = printed.filter((w) => {
      const n = left.get(w) ?? 0;
      left.set(w, n - 1);
      return n <= 0 && short.some((c) => w.includes(c));
    });
    return [{ sheet: sheet.name, page: t.page, words }];
  });
}
