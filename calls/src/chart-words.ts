// What a change of a Word file's or a deck's chart leaves of the words it took out of it, beside the chart itself: in its
// alternative text, where a person worded that, and in the workbook behind it.
import type { OpenDocument } from "@agentic-office/contracts";
import { leftInChartBook, placesSaid } from "@agentic-office/service/core/chart-book";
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
  return charts.flatMap(({ line, part, beside }): Note[] => {
    const [old, own] = [was, now].map((doc) => chartWords(doc, part).map((x) => x.text)) as [string[], string[]];
    const gone = goneWords(old, own);
    if (gone.size === 0) return [];
    const texts = beside.flatMap(({ line: at, text }): Note[] => {
      const words = stretchesLeft(text, gone);
      return words.length === 0 ? [] : [{ code: "words_left", line: at, said: `The chart says ${listed(words)} no more, and its alternative text still does: "${text}".`, words }];
    });
    const left = leftInChartBook(was, now, part);
    if (left === null) return texts;
    const { words, cells } = left;
    return [...texts, { code: "in_chart_book", line, said: `The chart says ${listed(words)} no more, and the workbook behind it, which "Edit Data" opens, still does: ${placesSaid(left)}. An edit { chart, trim: true } takes out of it what the chart does not draw.`, words, cells }];
  });
}
