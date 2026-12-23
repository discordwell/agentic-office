// A chart of a deck whose legend or title shows "Series 1", the name a program gives a series that nobody named: a
// viewer is told nothing of what the bars are. A slide that speaks of series itself, as of a programme on television,
// means the word.
import { every, some, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import type { ChartRead } from "@agentic-office/service/core/charts";
import { plainText } from "@agentic-office/service/core/pieces";
import { chartsOn } from "./deck-chart-told.ts";
import type { DeckLook } from "./parts.ts";
import { quoted, saidOnce, type Spot } from "./said-once.ts";

const UNNAMED = /^(?:series|serie|série|datenreihe|reeks)\s?\d+$/iu;
const SPOKEN = /(?<!\p{L})(?:series|serien?|séries?|datenreihen?|reeks(?:en)?)(?!\p{L})/iu;

interface Unnamed extends Spot {
  readonly name: string;
}

/** The names it shows: in its legend, or that of its only series as its title, which PowerPoint writes where none is typed. */
const shownIn = ({ series, legend, title, titleDeleted }: ChartRead): string[] =>
  legend === null && !(series.length === 1 && title === null && !titleDeleted) ? [] : series.flatMap((s) => (s.name === null ? [] : [s.name.text.trim()]));

const unnamedIn = (read: DeckRead): Unnamed[] =>
  read.deck.slides.flatMap((s, i): Unnamed[] => {
    const names = s.hidden ? [] : chartsOn(read, s).flatMap((c) => shownIn(c.read)).filter((n) => UNNAMED.test(n));
    const spoken = names.length > 0 && every(s.pieces).some((p) => (p.text?.paragraphs ?? []).some((x) => SPOKEN.test(plainText(x))));
    return spoken ? [] : names.map((name) => ({ key: "chart unnamed", slide: i + 1, name }));
  });

export const chartNames = (look: DeckLook): Finding[] =>
  saidOnce(look, unnamedIn, (spots) => {
    const names = [...new Set(spots.map((x) => quoted(x.name)))];
    return {
      seen: `the chart shows ${some(names)}, the name a program gives a series that nobody named`,
      fix: "Name each series by what it draws, in the chart and in its data sheet (python-pptx: add_series(name, values))",
      rank: 2,
    };
  });
