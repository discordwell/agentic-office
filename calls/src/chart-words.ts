// What a change of a Word file's or a deck's chart leaves of the words it took out of it, beside the chart itself: its
// alternative text, where a person worded that.
import type { OpenDocument } from "@agentic-office/contracts";
import { chartWords, goneWords, stretchesLeft } from "@agentic-office/service/core/charts";
import type { PartName } from "@agentic-office/types";
import type { Note } from "./types.ts";

/** A chart of the file made: its line, its part, and the texts beside it, each with the line it stands on. */
export interface ShownChart {
  readonly line: string;
  readonly part: PartName;
  readonly beside: readonly { readonly line: string; readonly text: string }[];
}

export const listed = (words: readonly string[]): string => words.map((w) => `"${w}"`).join(", ");

export function chartWordsLeft(was: OpenDocument, now: OpenDocument, charts: readonly ShownChart[]): Note[] {
  return charts.flatMap(({ part, beside }): Note[] => {
    const [old, own] = [was, now].map((doc) => chartWords(doc, part).map((x) => x.text)) as [string[], string[]];
    const gone = goneWords(old, own);
    return gone.size === 0 ? [] : beside.flatMap(({ line, text }): Note[] => {
      const words = stretchesLeft(text, gone);
      return words.length === 0 ? [] : [{ code: "words_left", line, said: `The chart says ${listed(words)} no more, and its alternative text still does: "${text}".`, words }];
    });
  });
}
