// The colour a form's guidance is written in, "Type your answer here." in grey: paler than the text the document is
// read in, and no look for the words that take the guidance's place. White and near-white are a dark fill's text.
import { contrast } from "../checks/sheet-look.ts";

/** Words of one colour, "auto" or six hex digits, and how many characters they are. */
export interface Inked {
  readonly color: string;
  readonly n: number;
}

const PAPER = "FFFFFF";
/** A colour's contrast on white paper: 21 for black. */
const onPaper = (color: string): number =>
  /^[0-9a-f]{6}$/iu.test(color) ? contrast(color, PAPER) : 21;
/** Below it a colour is too faint for text a document is read in (WCAG 2's least, 1.4.3): 808080 has 3.9. */
const FAINT = 4.5;
/** Below it a colour beside darker text is guidance's or an aside's: 595959 has 7, 404040 has 10.4. */
const PALE = 8;
/** Below it a colour is not seen on white. */
const SEEN = 1.5;

/** The darkest colour that a fiftieth or more of the words have: a form's labels are few beside its guidance. */
export function textInk(words: readonly Inked[]): string {
  const by = new Map<string, number>();
  for (const w of words) by.set(w.color, (by.get(w.color) ?? 0) + w.n);
  const all = words.reduce((sum, w) => sum + w.n, 0);
  const had = [...by].filter(([, n]) => n > 0 && n * 50 >= all).map(([color]) => color);
  return had.sort((a, b) => onPaper(b) - onPaper(a))[0] ?? "auto";
}

/** Whether `color`, set by hand on words, is guidance's in a document whose text is of colour `text` (textInk). */
export function isGuidanceInk(color: string, text: string): boolean {
  const on = onPaper(color);
  return on >= SEEN && (on < FAINT || (on < PALE && on < onPaper(text)));
}
