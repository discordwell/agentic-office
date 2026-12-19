// A chart's piece line says what the file holds: `chart, clustered column, "Title", 1 series × 3 categories`. Its
// title edited in the quotes is the chart's title edited, as on its `title:` line; its kind and counts change on no
// save from there, so a word of them edited is named on that line rather than dropped as already held.
import type { ChartNode, PieceNode } from "@agentic-office/service/ao/deck";
import { q, type Problem } from "./change.ts";

/** The chart's words after its placeholder's name: its kind, the title it quotes, and its counts. */
const SUMMARY = /(?:^|· )chart, (.*?)(?:, "(.*)")?, (\d+ series(?: × \d+ categories)?)$/u;

interface Summary {
  readonly kind: string;
  readonly title: string | null;
  readonly counts: string;
}

function summaryOf(label: string): Summary | null {
  const m = SUMMARY.exec(label);
  return m === null ? null : { kind: m[1] ?? "", title: m[2] ?? null, counts: m[3] ?? "" };
}

const sized = (c: ChartNode): string => `${c.series.length} × ${c.categories?.list.length ?? 0}`;

/**
 * The chart's lines as a save reads them: its title the one quoted on its piece line where only that line changed
 * it. A changed kind, counts its lines do not change, or a title written otherwise on its `title:` line are named.
 */
export function headTitle(
  file: string,
  base: PieceNode,
  now: PieceNode,
  chart: ChartNode,
  problems: Problem[],
): ChartNode {
  const [was, is] = [summaryOf(base.label), summaryOf(now.label)];
  if (was === null || base.chart === null || now.label === base.label) return chart;
  const at = { file, line: now.line };
  const a = base.anchor ?? "";
  const counted = is?.counts === was.counts || sized(chart) !== sized(base.chart);
  if (is === null || is.kind !== was.kind || !counted) {
    problems.push({
      at,
      why: `{${a}}'s line says what the file holds, ${q(`chart, ${was.kind}`)} with ${was.counts}, and a save changes neither there: its series and categories change on their own lines under it; for another kind, make a new chart (the guide's \`chart line\`) and delete this one`,
    });
    return chart;
  }
  const [had, has] = [base.chart.title?.text ?? "", chart.title?.text ?? ""];
  if (is.title === was.title || is.title === null || is.title === has) return chart;
  if (has !== had) {
    problems.push({
      at,
      why: `{${a}}'s title is ${q(is.title)} on this line and ${q(has)} on its \`title:\` line, which the save writes: write it once, on its \`title:\` line`,
    });
    return chart;
  }
  return { ...chart, title: { text: is.title, line: now.line } };
}
