// The places of a file that hold words, as each format's reader gives them to the checks of what a save left untrue:
// where each is, its words as a reader sees them, and what kind of place it is.

import { datesIn } from "./dates.ts";
import { figuresIn } from "./figures.ts";
import { namesIn } from "./names.ts";

/**
 * `line`: a paragraph or a text cell. `head`: a title or a heading. `row`: a table's row, or a cell of a labelled
 * figure. `running`: what every page repeats, a header, a footer or a print title. `aside`: a note under or beside the
 * text. `unseen`: what no page shows and others find, a property, a picture's alt text.
 */
export type PlaceKind = "line" | "head" | "row" | "running" | "aside" | "unseen";

export interface Place {
  /** What names the place across a save: a line's anchor, a cell's address. */
  readonly id: string;
  /** Where the agent finds it: "body.md line 14". */
  readonly at: string;
  readonly text: string;
  readonly kind: PlaceKind;
  /** A row's cells, in order, and what names its table. */
  readonly cells?: readonly string[];
  readonly table?: string;
  /** Which of its cells hold formulas, whose results no one writes by hand, and where each cell is, in a workbook. */
  readonly formulas?: ReadonlySet<number>;
  readonly ats?: readonly string[];
  /** Of one cell alone: what its row starts with, as its label. */
  readonly label?: string;
  /** What its words are about beside themselves: the labels over a table's columns, the row a cell's note is on. */
  readonly under?: string;
  /** The number or letter it stands under, less its brackets and stop: "7", "4.2", "a". */
  readonly mark?: string;
  /** Of a list's item, how deep it stands: 0 for the outermost. */
  readonly item?: number;
  /** A formula's result, which no one writes by hand. */
  readonly computed?: true;
  /** No line of the folder writes it. */
  readonly lineless?: true;
}

/** Words beside its date, figure or name past which what follows a colon is a sentence and no value. */
const SAID = 2;

/** The label of a place that gives a value under one: a row's first cell, or "Closing date" of "Closing date: 14 May 2027". */
export function labelOf(p: Place): string | null {
  if (p.label !== undefined) return p.label;
  if (p.cells !== undefined) {
    const [first = "", ...rest] = p.cells.filter((c) => c.trim() !== "");
    return rest.length > 0 && /\p{L}/u.test(first) ? first : null;
  }
  const m = /^\s*(\p{L}[^:.!?]{1,40}):\s+(\S.{0,60})$/u.exec(p.text);
  if (m === null) return null;
  const value = [...datesIn(m[2] ?? ""), ...figuresIn(m[2] ?? ""), ...namesIn(m[2] ?? "")]
    .reduce((t, v) => t.replace(v.text, " "), m[2] ?? "");
  return (value.match(/\p{L}{2,}/gu) ?? []).length > SAID ? null : (m[1] ?? null);
}

/** The sentence, or the row, that holds the character at `at`. */
export function sentenceAt(text: string, at: number): string {
  let from = 0;
  for (const m of text.matchAll(/(?<=[^.\s]{3}[.!?])\s+(?=\p{Lu})|\n/gu)) {
    if (m.index >= at) return text.slice(from, m.index);
    from = m.index + m[0].length;
  }
  return text.slice(from);
}
