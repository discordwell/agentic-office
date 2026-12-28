// A chart whose lines stand under another piece's, as where a new line was put among them or the chart's own line was
// moved: they hold no anchors, so they would be read as that piece's, its words or lines it does not take, and the chart
// would lose its series. Each line the folder showed under the chart that stands there no more, but as it was under
// another piece's line, is read at the end of the chart's own, unless the chart has another line of its key.
import { allPieces, parseSlide } from "@agentic-office/service/ao/deck";
import type { Noted } from "./change.ts";
import { knownOf, type DeckBase } from "./folder.ts";

const ANCHOR = /^\s*\{([a-z0-9]+)\} /u;
const CHART = /^\s*(?:\{[a-z0-9]+\} )?(?:[^:]* · )?chart\b/u;
/** A line every piece takes, which says nothing of whose it is. */
const ANYONES = /^\s*(?:alt|alt title|title|link):/u;

const NO_LINE = /^\s*(?:⚑|$)/u;

const depthOf = (l: string): number => l.search(/\S|$/u);
/** What a chart's line sets: `legend`, `series "Hazel"`. */
const keyOf = (l: string): string => l.trim().replace(/^(series "[^"]*"|[^:]*).*$/u, "$1");

/** Each chart of the slides with the lines the folder shows under it, by its anchor. */
function chartsOf(base: DeckBase): Map<string, readonly string[]> {
  const out = new Map<string, readonly string[]>();
  for (const s of base.slides) {
    const text = base.files[s.file] ?? "";
    if (!/\bchart\b/u.test(text)) continue;
    const lines = text.split("\n");
    for (const p of allPieces(parseSlide(text, knownOf(base), base.layouts).pieces))
      if (p.anchor !== null && p.chart !== null) out.set(p.anchor, lines.slice(p.line, p.last).filter((l) => !NO_LINE.test(l)));
  }
  return out;
}

/** Where the block that `lines[at]` heads ends: the first line after it that is not under it. */
function endOf(lines: readonly string[], at: number): number {
  const next = lines.findIndex((l, i) => i > at && !NO_LINE.test(l) && depthOf(l) <= depthOf(lines[at] ?? ""));
  return next < 0 ? lines.length : next;
}

/** The first run of such lines under a piece that is no chart, from its first to its last; null with none. */
function runOf(lines: readonly string[], lost: ReadonlySet<string>): readonly [number, number] | null {
  const charts = lines.flatMap((l, i) => (CHART.test(l) ? [[i, endOf(lines, i)] as const] : []));
  const at = lines.flatMap((l, i) => (lost.has(l) && !charts.some(([from, end]) => i > from && i < end) ? [i] : []));
  const [first] = at;
  if (first === undefined) return null;
  const depth = depthOf(lines[first] ?? "");
  const next = lines.findIndex((l, i) => i > first && !NO_LINE.test(l) && depthOf(l) < depth);
  const run = at.filter((i) => next < 0 || i < next);
  return run.every((i) => ANYONES.test(lines[i] ?? "")) ? null : [first, (run.at(-1) ?? first) + 1];
}

/** The agent's files with each chart's lines under the chart. */
export function chartsWhole(
  base: DeckBase,
  files: ReadonlyMap<string, string>,
): { readonly files: ReadonlyMap<string, string>; readonly noted: readonly Noted[] } {
  const out = new Map(files);
  const noted: Noted[] = [];
  const charts = chartsOf(base);
  const headOf = (lines: readonly string[], anchor: string): number => lines.findIndex((l) => ANCHOR.exec(l)?.[1] === anchor);
  for (const [file, text] of files) {
    if (!file.startsWith("slides/") || text === base.files[file]) continue;
    let lines: readonly string[] = text.split("\n");
    for (const [anchor, shown] of charts) {
      const at = headOf(lines, anchor);
      if (at < 0) continue;
      const end = endOf(lines, at);
      const keys = new Set(lines.slice(at + 1, end).map(keyOf));
      const run = runOf(lines, new Set(shown.filter((l) => !keys.has(keyOf(l)))));
      if (run === null) continue;
      const own = lines.slice(...run);
      const [above, below] = [lines.slice(0, end), lines.slice(end)];
      lines =
        run[0] >= end
          ? [...above, ...own, ...below.toSpliced(run[0] - end, own.length)]
          : [...above.toSpliced(run[0], own.length), ...own, ...below];
      noted.push({ at: { file, line: headOf(lines, anchor) + 1 }, note: `this chart's lines under another line, from \`${keyOf(own[0] ?? "")}\` on, are read as its own` });
    }
    out.set(file, lines.join("\n"));
  }
  return { files: out, noted };
}
