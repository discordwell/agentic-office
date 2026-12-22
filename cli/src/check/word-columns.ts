// A last page in columns whose text all stands in the first one, more than half a page of it, beside nothing: Word
// makes columns equally long only over a continuous section break.
import type { Laid, PageNote } from "../page-note.ts";

/** Less of the page than this, as a share of its height, is the end of a text and no column left empty. */
const LONG = 0.5;
/** Lines nearer than this share of a text's own step stand side by side. */
const BESIDE = 0.6;

export function emptyColumn({ pages, lines, placing }: Laid): PageNote[] {
  const i = pages.length - 1;
  const [page, of] = [pages[i], placing.of[i]];
  const end = lines.findLastIndex((l) => l.foot !== undefined);
  if (page?.feet === undefined || of === undefined || lines[end]?.columns !== true) return [];
  const start = lines.findLastIndex((l, k) => k < end && l.foot !== undefined) + 1;
  const last = lines.length - 1;
  const own = of.flatMap((at, k) => (at >= start && at <= last ? [{ at, foot: page.feet?.[k] ?? 0, top: page.tops?.[k] ?? 0 }] : []));
  // Words or a picture whose place is not known may stand in the second column.
  if (own.length === 0 || (placing.body[i] ?? []).some((body, k) => body && (of[k] ?? -1) < 0)) return [];
  if (lines.slice(Math.min(...own.map((l) => l.at)), last + 1).some((l) => l.draws.object === true)) return [];
  const text = own.filter((l) => lines[l.at]?.row === undefined).toSorted((a, b) => a.foot - b.foot);
  const steps = text.slice(1).map((l, k) => l.foot - (text[k]?.foot ?? 0));
  const step = steps.toSorted((a, b) => a - b)[Math.floor(steps.length / 2)] ?? 0;
  const beside = steps.some((s) => s < step * BESIDE) || text.some((l, k) => l.at < (text[k - 1]?.at ?? 0));
  const long = Math.max(...own.map((l) => l.foot)) - Math.min(...own.map((l) => l.top));
  if (beside || long < LONG) return [];
  return [
    {
      key: "empty column",
      page: page.page,
      at: `page ${page.page}, the last`,
      seen: "its text stands in the first column alone, and the rest of the page beside it is empty",
      fix: "End the text with a continuous section break, over which Word makes the columns equally long",
    },
  ];
}
