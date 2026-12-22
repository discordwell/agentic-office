// The [ ] a line, or a cell's paragraph, starts with: its look words and its style tag.
import { bracketEnd } from "@agentic-office/contracts/marks";

const LINE = /^\[([^\]^][^\]]*)\](?= |$)/u;
const CELL = /^\[([^\]]+)\](?: |$)/u;

/**
 * `m`, unless the text's first [ opens a span whose words hold brackets, as in [\[Issue\] \[Date\]]{colour 808080}, its
 * own ] in a later paragraph of the cell too.
 */
function unlessSpan(m: RegExpExecArray | null): RegExpExecArray | null {
  if (m?.[1]?.endsWith("\\") !== true) return m;
  const end = bracketEnd(m.input, 0);
  return end < 0 || /^[{(]/u.test(m.input.slice(end + 1)) ? null : m;
}

/** A line's leading [ ], its words in group 1; the space after it is not part of the match. */
export const lineLead = (text: string): RegExpExecArray | null => unlessSpan(LINE.exec(text));
/** A cell paragraph's leading [ ], its words in group 1, with the space after it. */
export const cellLead = (text: string): RegExpExecArray | null => unlessSpan(CELL.exec(text));
