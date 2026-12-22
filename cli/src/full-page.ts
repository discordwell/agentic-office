// A page of a Word file that its text fills to within a line of its foot, at the file's end or before a page break: Word
// sets lines a little apart from the drawing and may carry the last one onto a page more. It is said of a page or two
// that the text starts anew, a notice or a form: over a longer run Word's lines end elsewhere by more than one anyway.
import { feetDown } from "./lines-down.ts";
import { asked, empties, nameOf, quoted, type Laid, type PageNote } from "./page-note.ts";
import { givesBack } from "./page-tails.ts";

/** At most this many pages from the text's start anew to its end. */
const RUN = 2;

/** Whether the text starts anew on page `i` or at most RUN - 1 pages before it. */
function short({ lines, placing }: Laid, i: number): boolean {
  for (let k = i; k > i - RUN; k--) {
    const before = placing.ends[k - 1];
    if (k === 0 || (before != null && asked(lines, before))) return true;
    if (before == null) return false;
  }
  return false;
}

/** The step from one line to the next on a page, as a share of its height: the median; null for a page of one line. */
function stepOf(feet: readonly number[]): number | null {
  const steps = feet.slice(1).map((f, k) => f - (feet[k] ?? f));
  return steps.sort((a, b) => a - b)[Math.floor(steps.length / 2)] ?? null;
}

/** The page's last line and what comes after it; null where the page's end is not known or the text runs on. */
function endOn({ lines, placing }: Laid, i: number, pages: number): { readonly last: number; readonly key: string; readonly blank: number } | null {
  const end = placing.ends[i];
  if (i === pages - 1) {
    const last = Math.max(-1, ...(placing.of[i] ?? []));
    const blank = empties(lines, { page: i, last, next: lines.length, within: false });
    return last < 0 ? null : { last, key: "full at the end", blank: blank.length };
  }
  if (end == null || !asked(lines, end)) return null;
  return { last: end.last, key: `full before ${nameOf(lines, end.next)}`, blank: 0 };
}

/** Each such page. */
export function fullNotes(laid: Laid): PageNote[] {
  const { pages, lines, placing } = laid;
  return pages.flatMap((p, i): PageNote[] => {
    const body = placing.body[i] ?? [];
    const end = endOn(laid, i, pages.length);
    // Words the folder's text does not hold, a note's or a text box's, may stand below the text.
    if (end === null || !short(laid, i) || body.some((own, k) => own && (placing.of[i]?.[k] ?? -1) < 0)) return [];
    const section = lines.slice(end.last).find((l) => l.foot !== undefined);
    const feet = feetDown(p, body);
    const [foot, step] = [feet.at(-1), stepOf(feet)];
    if (section?.foot === undefined || section.columns === true || foot === undefined || step === null) return [];
    if ((section.foot - foot) / step - end.blank >= 1) return [];
    const at = `page ${p.page}`;
    return [
      {
        key: end.key,
        page: p.page,
        at,
        seen: `it is full by a hair, and Word may carry its last line, ${nameOf(lines, end.last)} ${quoted(laid, i, end.last)}, onto a page more`,
        fix: `Where the words are yours to cut, a line less on ${at} leaves it room${givesBack(laid, i, end.last)}`,
      },
    ];
  });
}

export const isFull = (n: PageNote): boolean => n.key.startsWith("full ");
