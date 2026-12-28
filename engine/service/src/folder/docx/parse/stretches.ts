// Where the words stand in a line the folder shows: after its [ ], marker and ⟨label⟩; in a row, in each paragraph of
// each cell after the same; in a text box, between the quotes of each of its paragraphs.
import { MERGED, MERGED_ABOVE, partWords, splitOutside } from "./cell.ts";
import { lineLead } from "./lead.ts";
import { blockLead } from "./line.ts";
import { ROW_LEAD } from "./table-words.ts";

/** One paragraph's words, by their offsets in the line's text. */
export interface Stretch {
  readonly from: number;
  readonly to: number;
  /** They are a text box's, which shows its links alone: any other sign in them is itself. */
  readonly boxed?: true;
}

const BOX = /^⟦text box: "(?=[^⟧]*"[^"⟧]*⟧$)/u;
/** What a note's own first paragraph starts with, "[^1]: ". */
const NOTE_LEAD = /^(?:\[[^\]^][^\]]*\] )?\[\^e?\w+\]: ?/u;

/** The parts of `text`, which starts at `at` of its line, that `sep` parts. */
function parted(text: string, at: number, sep: string): Stretch[] {
  let from = at;
  return splitOutside(text, sep).map((part) => {
    const one = { from, to: from + part.length };
    from = one.to + sep.length;
    return one;
  });
}

/** The paragraphs a text box quotes, `box` its token's text from `at` on. */
function quoted(box: string, at: number): Stretch[] {
  const open = BOX.exec(box)?.[0].length ?? 0;
  return parted(box.slice(open, box.lastIndexOf('"')), at + open, '" · "').map((s) => ({ ...s, boxed: true }));
}

/** `line`: a line's text without its anchor. `part`: where it stands, as a header's [ ] and a note's [^1] say too. */
export function stretchesOf(line: string, part: string): Stretch[] {
  const lead = line.length - line.trimStart().length;
  const own = line.slice(lead);
  if (BOX.test(own)) return quoted(own, lead);
  const row = lead + (ROW_LEAD.exec(own)?.[0].length ?? 0);
  if (line.startsWith("| ", row)) {
    const cells = parted(line.slice(row + 2, -2), row + 2, " | ");
    return cells.flatMap((cell) =>
      parted(line.slice(cell.from, cell.to), cell.from, "¶").flatMap(({ from, to }) => {
        // The spaces round a ¶ part its cell's paragraphs too.
        const start = from > cell.from && line[from] === " " ? from + 1 : from;
        const end = Math.max(start, to < cell.to && line[to - 1] === " " ? to - 1 : to);
        const words = partWords(line.slice(start, end));
        if (words === MERGED || words === MERGED_ABOVE) return [];
        return BOX.test(words) ? quoted(words, end - words.length) : [{ from: end - words.length, to: end }];
      }),
    );
  }
  if (/^⟦(?:table|section break|nested table)\b[^⟧]*⟧$/u.test(own)) return [];
  // The spaces a paragraph starts with are its words, and a # after them no heading's.
  let at = 0;
  if (part === "header" || part === "footer") for (let m = lineLead(line.slice(at)); m !== null; m = lineLead(line.slice(at))) at += m[0].length + 1;
  if (part === "footnotes" || part === "endnotes") at += NOTE_LEAD.exec(line.slice(at))?.[0].length ?? 0;
  return [{ from: line.length - blockLead(line.slice(at)).rest.length, to: line.length }];
}
