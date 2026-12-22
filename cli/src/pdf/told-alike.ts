// The lines of a PDF save's receipt that say the same of many fields or notes: the first few, then how many more and on
// which pages, so a save of hundreds is read at once and what ao did of any one beside its ask stands out.
import { pagesWord, type PagesNow } from "./pages-now.ts";

export interface Line {
  readonly text: string;
  /** What it says beside its place and words, which lines alike share; null for one said in full. */
  readonly like: string | null;
  readonly page: number;
}

/** More lines alike than LISTED are told by the first FIRST and a count. */
export const LISTED = 30;
const FIRST = 12;

/** `lines` with those alike past the first few as one: `more` names them, as `notes added`, and `file` holds them. */
export function toldAlike(
  lines: readonly Line[],
  now: PagesNow | null,
  file: string,
  more: string,
): string[] {
  const seen = new Map<string, number>();
  const alike = Map.groupBy(lines, (l) => l.like);
  return lines.flatMap((l): string[] => {
    const all = l.like === null ? [] : (alike.get(l.like) ?? []);
    if (l.like === null || all.length <= LISTED) return [l.text];
    const n = seen.get(l.like) ?? 0;
    seen.set(l.like, n + 1);
    if (n !== FIRST) return n < FIRST ? [l.text] : [];
    const rest = all.slice(FIRST);
    const pages = [...new Set(rest.map((x) => x.page))].sort((a, b) => a - b);
    return [`${file}: ${rest.length} more ${more} like these, on ${pagesWord(pages, now)}, each as ${file} now shows it`];
  });
}
