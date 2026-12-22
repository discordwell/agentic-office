// The `#` lines of a sheet's file that are the layout's own, laid out anew at each save: one that differs is a copy from
// before the last save, never an edit to refuse.
import { FORMS_LINE } from "./column-forms.ts";
import { STILL_LINE } from "./kept-at.ts";
import { HEADING } from "./parse.ts";

/** The sheet's head line, which says where its cells are, as a block's heading does (parse.ts). */
const LAYOUT_HEAD = /^# [^:]+: (?:empty|[A-Z]+\d+(?::[A-Z]+\d+)?, \d+ cells? with content)$/u;

/** A layout's own `#` line: one it holds, its head, a column's formulas, or one it put under a kept line. */
export const ownFact = (text: string, heads: ReadonlySet<string>): boolean =>
  heads.has(text) || LAYOUT_HEAD.test(text) || HEADING.test(text) || FORMS_LINE.test(text) || STILL_LINE.test(text);
