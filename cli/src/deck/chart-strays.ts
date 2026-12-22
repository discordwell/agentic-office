// A line under a chart that is none of a chart's lines. A chart holds no words of its own, so no save writes one: a
// series typed without its word or its quotes is told the line that adds it, a size typed as a line of its own
// (`labels 16 pt`) is told the `text size:` line that sets it, a setting no save has (`tick marks: outside`) the
// lines a chart takes, and other words the text box that holds them.
import { CHART_TEXT_PARTS } from "@agentic-office/contracts/deck";
import type { ParaNode, PieceNode } from "@agentic-office/service/ao/deck";
import { q, type Problem } from "./change.ts";

/** A size in points at a line's end, `labels 16 pt`, or a bare number after a word for it, `font size: 16`. */
const SIZE = /(?:^|\s)(\d+(?:\.\d+)?) ?pt$|\b(?:size|text|font|labels?|legend)\b.*\s(\d+(?:\.\d+)?)$/iu;

/** The chart's text a line's words name, the longest name first: a category axis title before a category axis. */
const PARTS = [...CHART_TEXT_PARTS].sort((a, b) => b.length - a.length);
const partOf = (words: string): string | undefined =>
  PARTS.find((p) => words.includes(p)) ?? (/\blabels?\b/u.test(words) ? "data labels" : undefined);

/** A setting of a chart as an agent types one, `tick marks: outside`, by the part of a chart its key names. */
const SETTING =
  /^(?=[^:]*\b(?:grid ?lines?|ax[ei]s|ticks?|labels?|markers?|colou?rs?|gap|overlap|smooth|style|border|background|font|plot)\b)[a-z][a-z -]*:/iu;
const TAKES =
  "`title:`, `categories:`, `series \"Name\":` with its `· colour accent1`, `· data labels`, `· as line` or `· on second axis`, `axes \"Month\" / \"Sales\"`, `data labels`, `gridlines:`, `text size:`, `text colour:`, `legend:`, `number format:`, `value axis:`, `first at top`, `labels:`, `stacked` and `alt:`";

/** A series typed with no quotes round its name, or without the word: `Peas: 3 · 4 · 5`. */
const SERIES = /^(?:series:? )?["'“]?([^"'“”:]+?)["'”]?: *((?:[^\p{L}·|;]*\d[^\p{L}·|;]*)(?:[·|;][^\p{L}·|;]*)+)$/iu;

function why(text: string): string {
  const [, name, values = ""] = SERIES.exec(text) ?? [];
  if (name !== undefined && !SETTING.test(text)) return `${q(text)} is no line of a chart: a series is written \`series "${name}": ${values.trim()}\``;
  const m = SIZE.exec(text);
  const pt = m?.[1] ?? m?.[2];
  if (pt === undefined && /^labels:/u.test(text))
    return `${q(text)} is no place for the categories' names: write \`labels: low\`, clear of bars below zero, high or next to axis`;
  if (pt === undefined && SETTING.test(text))
    return `${q(text)} is no line a chart takes: it takes ${TAKES}, and a save sets nothing else of a chart, so delete the line`;
  if (pt === undefined)
    return `${q(text)} is no line of a chart, which holds no words of its own: write them in a new \`text box\` line`;
  const part = partOf(text.toLowerCase());
  const all = `\`text size: ${pt} pt\``;
  const form = part === undefined ? all : `\`text size: ${part} ${pt} pt\`, or ${all} for every text of the chart`;
  return `${q(text)} is no line of a chart: its texts' sizes go on its text size line, ${form}`;
}

/** A piece's paragraphs without the new lines under a chart, each of those named with what to write. */
export function chartParas(file: string, p: PieceNode, problems: Problem[]): readonly ParaNode[] {
  const isNew = (x: ParaNode): boolean => x.anchor === null;
  problems.push(...p.paras.filter(isNew).map((x) => ({ at: { file, line: x.line }, why: why(x.text) })));
  return p.paras.filter((x) => !isNew(x));
}
