// A level of a list's definition made for a clause number typed on a line that joins the list there (SetList.form,
// folder diff/outline.ts), where the definition lacks the level or no paragraph shows it: its text is the shown level
// above's, its end off, then ".%n" and the typed end ("%1%2" gives "%1%2.%3" for C1.1 under C1), decimal from 1, and
// each level between them the same way. A level made new takes the indents of the shown level it goes on from, or, where
// its line copied an item of another list, all that item's level is but its number; one the definition has keeps its
// own. A level some paragraph shows keeps the document's form.
import { levelsOf, type Numbering } from "./numbering.ts";
import type { StyleSheet } from "./styles.ts";
import { clauseNumber } from "./typed-numbers.ts";

/** The levels of definition `abstract` a format makes, each by its new w:lvlText, and the shown level they go on from. */
export interface LevelsMade {
  readonly k: "levels";
  readonly abstract: string;
  readonly texts: ReadonlyMap<number, string>;
  readonly from: number;
  /** The level of another definition that level `at` looks as: the one of the item its line copied. */
  readonly look?: { readonly at: number; readonly abstract: string; readonly level: number };
}

/**
 * The levels list `numId` needs made so that level `level` numbers as `form` was typed, or null where it needs none
 * (the level is shown, or the list overrides it) or none can be made (no shown level above it). `copied`: the list item
 * the line copied, whose level it looks as.
 */
export function levelsMade(
  numbering: Numbering,
  sheet: StyleSheet,
  numId: number,
  level: number,
  form: string,
  shown: (abstract: string, level: number) => boolean,
  copied: { readonly listId: number; readonly level: number } | null = null,
): LevelsMade | null {
  const typed = clauseNumber(form);
  const num = numbering.nums.get(numId);
  if (typed === null || num === undefined || (num.overrides.get(level)?.level ?? null) !== null)
    return null;
  const abstract = levelsOf(numbering, sheet, num.abstract);
  const levels = numbering.abstracts.get(abstract);
  if (levels === undefined || (levels.has(level) && shown(abstract, level))) return null;
  let from = level - 1;
  while (from >= 0 && !(levels.has(from) && shown(abstract, from))) from--;
  const above = levels.get(from);
  if (above === undefined) return null;
  const texts = new Map<number, string>();
  let text = above.text;
  for (let k = from + 1; k <= level; k++) {
    text = `${text.replace(/[.)]$/u, "")}.%${k + 1}${typed.end}`;
    texts.set(k, text);
  }
  const own = copied === null ? undefined : numbering.nums.get(copied.listId);
  const look =
    copied === null || own === undefined
      ? {}
      : {
          look: {
            at: level,
            abstract: levelsOf(numbering, sheet, own.abstract),
            level: copied.level,
          },
        };
  return { k: "levels", abstract, texts, from, ...look };
}
