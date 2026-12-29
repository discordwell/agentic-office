// The words the rules of a workbook's sheets hold: a colour rule that tests a column for "Timber", a drop-down that
// offers it. Once every row that said it says "Wood" since a save, the rule colours nothing and the drop-down refuses
// the cells' own word, and neither shows an error. A drop-down's choices are typed, or read from cells. The same reading as a formula's (looked-up.ts): a next state, or a
// word another rule or the drop-down knows, is no new name.
import type { RangeAt } from "@agentic-office/types";

/** A word the cells of a drop-down's column hold in place of one it offers. */
export interface NewName {
  readonly line: RangeAt;
  readonly word: string;
}
