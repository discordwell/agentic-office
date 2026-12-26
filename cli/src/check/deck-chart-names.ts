// A chart of a deck whose legend or title shows "Series 1", the name a program gives a series that nobody named: a
// viewer is told nothing of what the bars are. A slide that speaks of series itself, as of a programme on television,
// means the word. And one of several series with neither a legend nor their names beside them, as python-pptx draws every
// chart: nobody can tell which bars are whose.
import { every, some, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import type { ChartRead } from "@agentic-office/service/core/charts";
import { partXml } from "@agentic-office/service/core/opc";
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

/** Plots whose series a reader tells apart by a legend. */
const KEYED = /^(?:bar|bar3D|line|line3D|area|area3D|scatter|radar)Chart$/u;
const SERIES = /<c:ser>[\s\S]*?<\/c:ser>/gu;
/** A series that draws nothing itself, as the lower part of a waterfall's bars, its own look before its points' and labels'. */
const isUnseen = (ser: string): boolean => /<c:spPr>(?:(?!<\/c:spPr>)[\s\S])*?<a:noFill\/>/u.test(ser.replace(/<c:(?:dPt|dLbls|marker|cat|val|xVal|yVal|errBars|trendline)>[\s\S]*/u, ""));

interface Unkeyed extends Spot {
  readonly names: readonly string[];
}

const unkeyedIn = (read: DeckRead): Unkeyed[] =>
  read.deck.slides.flatMap((s, i): Unkeyed[] => {
    const charts = s.hidden ? [] : chartsOn(read, s).filter(({ read: c }) => c.legend === null && !c.ex && c.series.length > 1 && c.plots.every((p) => KEYED.test(p.local)));
    if (charts.length === 0) return [];
    const wordsOf = (is: (type: string) => boolean): string => every(s.pieces).filter((p) => is(p.placeholder?.type ?? "")).flatMap((p) => (p.text?.paragraphs ?? []).map((x) => plainText(x).toLowerCase())).join("\n");
    const [head, body] = [wordsOf((t) => /title$/iu.test(t)), wordsOf((t) => !/title$/iu.test(t))];
    return charts.flatMap(({ piece, read: c }): Unkeyed[] => {
      const texts = (piece.kept?.parts ?? []).flatMap((part) => {
        const x = partXml(read.doc, part);
        return x?.ok === true ? [x.xml.text] : [];
      });
      const drawn = texts.flatMap((t) => t.match(SERIES) ?? []);
      const names = c.series.map((x) => x.name?.text.trim() ?? "");
      const inside = (text: string): number => names.filter((n) => n !== "" && text.includes(n.toLowerCase())).length;
      // Words beside the chart may tell all but one apart; a title that names one of them says what the chart is about.
      const isTold = inside(body) >= names.length - 1 || inside(`${head}\n${body}\n${c.title?.text.toLowerCase() ?? ""}`) === names.length;
      const isLabelled = texts.some((t) => /<c:showSerName val="(?:1|true)"/u.test(t)) || c.series.some((x) => x.labels.some((l) => l.text.text.toLowerCase().includes(x.name?.text.trim().toLowerCase() ?? "\n")));
      return isLabelled || drawn.some(isUnseen) || names.includes("") || new Set(names).size < names.length || isTold ? [] : [{ key: "chart unkeyed", slide: i + 1, names }];
    });
  });

export const chartKeys = (look: DeckLook): Finding[] =>
  saidOnce(look, unkeyedIn, (spots, first) => ({
    seen: `${spots.length === 1 ? "the chart draws" : "the charts draw several series,"} ${some(first.names.map((n) => quoted(n)))}${spots.length === 1 ? "" : " on the first of them,"} and nothing on the slide says which is which`,
    fix: "Give it a legend (python-pptx: `chart.has_legend = True`, then `chart.legend.include_in_layout = False`), or the names beside what they draw",
    rank: 2,
  }));
