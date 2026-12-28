// The rules of `ao check` on a deck that reckon with how its pieces lie and what their words measure, and need no more
// than the two files. Those of a look at the slides come first: they are said beside a drawing too.
import type { DeckLook, Finder } from "@agentic-office/service/ao/found";
import { chapterInside } from "./deck-chapter-inside.ts";
import { hanging } from "./deck-hanging.ts";
import { headsUnmarked } from "./deck-heads-unmarked.ts";
import { outOfSections } from "./deck-out-of-sections.ts";
import { picturesMet } from "./deck-pictures-met.ts";
import { sectionsAstray } from "./deck-sections-astray.ts";
import { shrunkStill } from "./deck-shrunk-still.ts";
import { smallWords } from "./deck-small-words.ts";
import { standIns } from "./deck-stand-ins.ts";
import { tableHeads } from "./deck-table-heads.ts";
import { tableTurns } from "./deck-table-turns.ts";
import { unseenWords } from "./deck-unseen.ts";
import { wordsBeside } from "./deck-words-beside.ts";
import { wordsCrossed } from "./deck-words-crossed.ts";

export const SHOWN: readonly Finder<DeckLook>[] = [unseenWords, wordsCrossed, wordsBeside, smallWords, shrunkStill, tableHeads, tableTurns, standIns, outOfSections, chapterInside, sectionsAstray, picturesMet];
/** All of them. */
export const LAID_RULES: readonly Finder<DeckLook>[] = [...SHOWN, hanging, headsUnmarked];
