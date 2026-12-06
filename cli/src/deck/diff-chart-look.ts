// A chart's look on its lines: its `text size:` line, each of its texts' size in points by part (title, an axis, an
// axis title, data labels, legend), and a series line's `· colour X`, a theme colour such as accent1 or six hex
// digits. A changed size or colour goes as deck.chart's look op, which PowerPoint's own font size and series fill
// write. A new slide size leaves a chart's text at its size: only this line sets it.
import { nbsp, type ChartNode, type SeriesNode } from "@agentic-office/service/ao/deck";
import { change, q, type At, type Change, type Problem } from "./change.ts";
import { colourOf } from "./diff-colours.ts";

interface ChartCtx {
  readonly file: string;
  readonly slide: string;
  readonly chart: string;
  readonly expect: string;
}

const PART = /^(.+?) (\d+(?:\.\d+)?) ?pt$/u;

/** A `text size:` line's sizes by part, or the first part that is no size. */
export function sizesOf(text: string): Map<string, number> | { readonly bad: string } {
  const out = new Map<string, number>();
  for (const part of text.split("·").map((x) => x.trim())) {
    if (part === "") continue;
    const m = PART.exec(part);
    if (m === null) return { bad: part };
    out.set((m[1] ?? "").trim(), Number(m[2]));
  }
  return out;
}

/** Each part whose size the line changed, or why one is not written. */
function sizeAsks(
  c: ChartCtx,
  base: ChartNode,
  now: ChartNode,
  problems: Problem[],
): { part: string; pt: number }[] {
  if (now.sizes === null || now.sizes.text === (base.sizes?.text ?? "")) return [];
  const at = { file: c.file, line: now.sizes.line };
  const [was, is] = [sizesOf(base.sizes?.text ?? ""), sizesOf(now.sizes.text)];
  if ("bad" in is) {
    problems.push({
      at,
      why: `${q(is.bad)} is no text size: write each part with its size in points, as \`legend 18 pt\``,
    });
    return [];
  }
  const had = "bad" in was ? new Map<string, number>() : was;
  const unknown = [...is.keys()].filter((p) => !had.has(p));
  if (unknown.length > 0) {
    problems.push({
      at,
      why: `{${c.chart}} draws no ${unknown.join(" and no ")}: its texts are ${[...had.keys()].join(", ")}`,
    });
    return [];
  }
  return [...is].filter(([p, pt]) => had.get(p) !== pt).map(([part, pt]) => ({ part, pt }));
}

/** The base's series a line stands for: by place when the count is the same, else by name. */
function pairOf(base: ChartNode, now: ChartNode, s: SeriesNode, i: number): SeriesNode | undefined {
  return base.series.length === now.series.length
    ? base.series[i]
    : base.series.find((b) => b.name === s.name);
}

/** Each series whose line names a new colour, or why one is not written. */
function colourAsks(
  c: ChartCtx,
  base: ChartNode,
  now: ChartNode,
  problems: Problem[],
): { series: string; colour: string; line: number }[] {
  return now.series.flatMap((s, i) => {
    if (s.colour === null || s.colour === (pairOf(base, now, s, i)?.colour ?? null)) return [];
    const colour = colourOf(s.colour);
    if (colour === null) {
      problems.push({
        at: { file: c.file, line: s.line },
        why: `${q(s.colour)} is no colour: write six hex digits, or a theme colour such as accent1`,
      });
      return [];
    }
    return [{ series: nbsp(s.name), colour, line: s.line }];
  });
}

/** The chart's look op for the lines that changed its sizes or its series' colours; none when no line did. */
export function chartLookChanges(
  c: ChartCtx,
  base: ChartNode,
  now: ChartNode,
  problems: Problem[],
): Change[] {
  const sizes = sizeAsks(c, base, now, problems);
  const colours = colourAsks(c, base, now, problems);
  if (sizes.length === 0 && colours.length === 0) return [];
  const at: At = { file: c.file, line: now.sizes?.line ?? colours[0]?.line ?? null };
  const what = [
    ...(sizes.length === 0
      ? []
      : [`text size set: ${sizes.map((s) => `${s.part} ${s.pt} pt`).join(", ")}`]),
    ...colours.map((x) => `series "${x.series}" coloured ${x.colour}`),
  ].join("; ");
  const op = {
    chart: c.chart,
    expect: c.expect,
    sizes,
    seriesColours: colours.map(({ series, colour }) => ({ series, colour })),
  };
  return [change(at, `{${c.chart}} ${what}`, "deck.chart", op, [c.chart], c.slide)];
}
