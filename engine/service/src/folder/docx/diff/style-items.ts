// The items of a style's line of styles.md, parted by " · " as the folder writes them, or by the commas or spaces they were
// typed with, and the face that several of them write together: "Georgia 20", "bold".
import { holdsRuleWidth, isLangWord, runTogether } from "@agentic-office/contracts/marks";
import { atCommas } from "./commas.ts";
import { bothOf, FACE, faceOf, facePart, markedFace, scriptFace, type Face } from "./style-face.ts";
import { COUNT, INK, LIST_ITEM, spacingWord } from "./styles.ts";

const itemWord = (i: string): boolean =>
  [COUNT, INK, FACE, LIST_ITEM].some((form) => form.test(i)) ||
  faceOf(i) !== null ||
  isLangWord(i) ||
  scriptFace(i) !== null ||
  spacingWord(i, {});
/** A mark or an alignment in small letters before another word, which no font's name holds: "centered bold 14". */
const MIXED = /^(?:font )?(?:.* )?(?:bold|italic|underlined|size|centered|justified|(?:left|right)-aligned) \S.*\d/u;
/** The items a part of a line typed with no dots says: itself, or as a line writes "size 20", "1F4E79" and "bold". */
function itemSaid(part: string): readonly string[] | null {
  const marked = markedFace(part);
  if (marked !== null && !MIXED.test(marked) && itemWord(marked)) return [marked];
  if ((itemWord(part) && !MIXED.test(part)) || facePart(part) !== null && !/\d/u.test(part)) return [part];
  const size = /^(?:(?:font|text) )?size (\d+(?:\.\d+)?)(?: ?pt)?$/u.exec(part)?.[1];
  if (size !== undefined) return [`${size} pt`];
  const ink = /^#?(?=[0-9A-F]*\d)([0-9A-F]{6})$/iu.exec(part)?.[1];
  return ink === undefined ? null : [`colour ${ink}`];
}
/**
 * The items of a style's line, parted by " · ", or by commas where each is one, "Georgia 26, 6 pt after", or by spaces
 * alone, "Georgia 26 bold centered". `named`: the first is the style's name, whatever words it holds.
 */
export const itemsOf = (words: string, named: boolean): string[] =>
  words.split(" · ").flatMap((w, k) =>
    named && k === 0
      ? [w]
      : atCommas(w, itemWord).flatMap((x) =>
          (itemWord(x) && !MIXED.test(x)) || holdsRuleWidth(x) ? [x] : (runTogether(x, itemSaid) ?? [x]),
        ),
  );

/** The face a line's items write from the one at `at` on, its size or its marks in later ones too, and where they stand. */
export function faceIn(items: readonly string[], at: number, ink: string | undefined): readonly [Face | null, readonly number[]] {
  let face = at < 0 ? null : facePart(items[at] ?? "");
  const used = face === null ? [] : [at];
  items.forEach((item, k) => {
    const more = face === null || k <= at || item === ink ? null : facePart(item);
    const both = face === null || more === null ? null : bothOf(face, more);
    if (both === null) return;
    face = both;
    used.push(k);
  });
  return [face, used];
}
