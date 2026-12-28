// Where the words stand in a line the folder shows: after its [ ], marker and ⟨label⟩; in a row, in each paragraph of
// each cell after the same; in a text box, between its quotes, where they are no notation.
import { partWords, splitOutside } from "./cell.ts";
import { lineLead } from "./lead.ts";
import { blockLead } from "./line.ts";
import { ROW_LEAD } from "./table-words.ts";

/** One paragraph's words, by their offsets in the line's text. */
export interface Stretch {
  readonly from: number;
  readonly to: number;
  /** They are a text box's, as they are typed: a sign in them is itself. */
  readonly boxed?: true;
}

const BOX = /⟦(?:floating )?text box: "(?=[^⟧]*"[^"⟧]*⟧$)/u;

/** The parts of `text`, which starts at `at` of its line, that `sep` parts. */
function parted(text: string, at: number, sep: string): Stretch[] {
  let from = at;
  return splitOutside(text, sep).map((part) => {
    const one = { from, to: from + part.length };
    from = one.to + sep.length;
    return one;
  });
}

/** `line`: a line's text without its anchor. `placed`: a header's or footer's, whose first [ ] says where it stands. */
export function stretchesOf(line: string, placed: boolean): Stretch[] {
  const box = BOX.exec(line);
  if (box !== null) return [{ from: box.index + box[0].length, to: line.lastIndexOf('"'), boxed: true }];
  let at = line.length - line.trimStart().length;
  const height = ROW_LEAD.exec(line.slice(at));
  at += height?.[0].length ?? 0;
  if (line.startsWith("| ", at)) {
    const cells = parted(line.slice(at + 2, -2), at + 2, " | ");
    return cells.flatMap((cell) =>
      parted(line.slice(cell.from, cell.to), cell.from, "¶").map(({ from, to }) => {
        // The spaces round a ¶ part its cell's paragraphs too.
        const [start, end] = [from > cell.from && line[from] === " " ? from + 1 : from, to < cell.to && line[to - 1] === " " ? to - 1 : to];
        return { from: end - partWords(line.slice(start, Math.max(start, end))).length, to: Math.max(start, end) };
      }),
    );
  }
  if (line.startsWith("⟦", at) && /^⟦(?:table|section break|nested table)\b[^⟧]*⟧$/u.test(line.slice(at))) return [];
  for (let lead = placed ? lineLead(line.slice(at)) : null; lead !== null; lead = lineLead(line.slice(at))) at += lead[0].length + 1;
  return [{ from: line.length - blockLead(line.slice(at)).rest.length, to: line.length }];
}
