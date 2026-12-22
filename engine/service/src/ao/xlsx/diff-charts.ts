// charts.md against its layout: a changed line edits its chart with the parts that changed, a removed line deletes
// it, and a `chart:` line with no number adds one on its heading's sheet.
import type { ChartItem, ChartSeriesInput } from "@agentic-office/contracts";
import type { ChartLegendAt, ChartLookIn } from "@agentic-office/types";
import { lineWords, parseChart, type ChartLine, type ChartParts, type ChartsLayout } from "./charts.ts";
import type { Problem, SheetEdit } from "./edits.ts";

const PATH = "charts.md";

const seriesOf = (p: ChartParts): ChartSeriesInput[] =>
  p.series.map((s) => ({
    values: s.values,
    ...(s.name === null
      ? {}
      : { name: s.name.startsWith('"') ? { text: s.name.replace(/^"|"$/gu, "") } : s.name }),
  }));

const expectOf = (l: ChartLine): string => l.parts?.title ?? "untitled";

interface Asked {
  readonly item: ChartItem;
  readonly look?: ChartLookIn;
}
const legendOf = (p: ChartParts): ChartLegendAt | null => (p.legend === "none" ? null : p.legend);

/**
 * The legend, labels, stacking, first end, values at the points and alternative text a changed line asks for: a part
 * taken off is no legend, labels next to the axis, series side by side, no values or no text; a bar chart's first end
 * taken off leaves it where it is.
 */
function lookChange(was: ChartParts, now: ChartParts): ChartLookIn | null {
  const legend = legendOf(now) === legendOf(was) ? {} : { legend: legendOf(now) };
  const labels = now.labels ?? "nextTo";
  const tick = labels === (was.labels ?? "nextTo") ? {} : { tickLabels: labels };
  const stack = now.stack === was.stack ? {} : { stack: now.stack };
  const first = now.firstAt === null || now.firstAt === was.firstAt ? {} : { firstAt: now.firstAt };
  const values = now.labelled === was.labelled ? {} : { labels: now.labelled };
  const alt = now.alt === lineWords(was.alt) ? {} : { alt: now.alt };
  const look = { ...legend, ...tick, ...stack, ...first, ...values, ...alt };
  return Object.keys(look).length === 0 ? null : look;
}

function editItem(n: number, was: ChartParts, now: ChartParts, expect: string): Asked | null {
  const item: { -readonly [K in keyof ChartItem]?: ChartItem[K] } = { edit: n, expect };
  // An `at` taken off leaves the chart where it is.
  if (now.at !== null && now.at !== was.at) item.at = now.at;
  if (now.title !== lineWords(was.title)) item.title = now.title;
  if (now.categories !== was.categories) item.categories = now.categories;
  if (JSON.stringify(now.series) !== JSON.stringify(was.series)) item.series = seriesOf(now);
  const titles = was.axes === null ? null : { categories: lineWords(was.axes.categories), values: lineWords(was.axes.values) };
  if (JSON.stringify(now.axes) !== JSON.stringify(titles))
    item.axes = now.axes ?? { categories: null, values: null };
  if (now.numberFormat !== was.numberFormat) item.numberFormat = now.numberFormat;
  const look = lookChange(was, now);
  if (look !== null) return { item, look };
  return Object.keys(item).length === 2 ? null : { item };
}

function addItem(p: ChartParts): Asked {
  const look = {
    ...(p.legend === null ? {} : { legend: legendOf(p) }),
    ...(p.labels === null ? {} : { tickLabels: p.labels }),
    ...(p.stack === null ? {} : { stack: p.stack }),
    ...(p.firstAt === null ? {} : { firstAt: p.firstAt }),
    ...(p.labelled ? { labels: true } : {}),
    ...(p.alt === null ? {} : { alt: p.alt }),
  };
  const item: ChartItem = {
    add: p.kind as NonNullable<ChartItem["add"]>,
    title: p.title,
    ...(p.categories === null ? {} : { categories: p.categories }),
    series: seriesOf(p),
    ...(p.at === null ? {} : { at: p.at }),
    ...(p.axes === null ? {} : { axes: p.axes }),
    ...(p.numberFormat === null ? {} : { numberFormat: p.numberFormat }),
  };
  return Object.keys(look).length === 0 ? { item } : { item, look };
}

/** Whether the line is a chart the writer cannot change, which stays as it is: a changed line of one is a problem. */
function keptAsIs(
  base: ChartsLayout,
  sheet: string | null,
  t: string,
  line: number,
  out: { readonly seen: Set<string>; readonly problems: Problem[] },
): boolean {
  const n = /^chart (\d+):/u.exec(t)?.[1];
  const kept = sheet === null || n === undefined ? undefined : base.lines.get(`${sheet}!${n}`);
  if (kept === undefined || kept.parts !== null) return false;
  out.seen.add(`${sheet}!${n}`);
  if (t !== kept.text)
    out.problems.push({
      file: PATH,
      line,
      text: t,
      why: "this chart is kept as it is: the chart writer cannot change it",
    });
  return true;
}

/** A numbered line's edit of its chart, or why it is none. */
function changed(
  sheet: string,
  was: ChartLine | undefined,
  now: { readonly n: number; readonly parts: ChartParts },
  at: { readonly line: number; readonly from: SheetEdit["from"] },
  out: { readonly edits: SheetEdit[]; readonly problems: Problem[] },
): void {
  const text = at.from.after;
  if (was?.parts == null) {
    out.problems.push({
      file: PATH,
      line: at.line,
      text,
      why: `${sheet} has no chart ${now.n}: a new chart's line starts \`chart:\``,
    });
    return;
  }
  const asked = editItem(now.n, was.parts, now.parts, expectOf(was));
  if (asked !== null) out.edits.push({ kind: "chart", sheet, ...asked, from: at.from });
}

export function chartsEdits(
  base: ChartsLayout,
  text: string,
): { readonly edits: SheetEdit[]; readonly problems: Problem[] } {
  const edits: SheetEdit[] = [];
  const problems: Problem[] = [];
  const seen = new Set<string>();
  let sheet: string | null = null;
  for (const [k, raw] of text.replace(/\n$/u, "").split("\n").entries()) {
    const t = raw.trim();
    if (t.startsWith("## ")) sheet = t.slice(3).trim();
    if (t === "" || t.startsWith("#") || t === "(no charts)") continue;
    const line = k + 1;
    if (keptAsIs(base, sheet, t, line, { seen, problems })) continue;
    const parsed = parseChart(t);
    if (sheet === null) {
      problems.push({
        file: PATH,
        line,
        text: t,
        why: "a chart line goes under its sheet's ## heading",
      });
      continue;
    }
    if (typeof parsed === "string") {
      // A line that does not read is refused, and the chart its number names stays: only a removed line deletes one.
      seen.add(`${sheet}!${/^chart (\d+):/u.exec(t)?.[1] ?? ""}`);
      problems.push({ file: PATH, line, text: t, why: parsed });
      continue;
    }
    const key = `${sheet}!${parsed.n ?? ""}`;
    const was = base.lines.get(key);
    seen.add(key);
    const from = { file: PATH, lines: [line], before: was?.text ?? "", after: t };
    if (parsed.n === null) {
      edits.push({ kind: "chart", sheet, ...addItem(parsed.parts), from });
      continue;
    }
    changed(sheet, was, { n: parsed.n, parts: parsed.parts }, { line, from }, { edits, problems });
  }
  for (const [key, l] of base.lines)
    if (!seen.has(key))
      edits.push({
        kind: "chart",
        sheet: l.sheet,
        item: { delete: l.n, expect: expectOf(l) },
        from: { file: PATH, lines: [l.line], before: l.text, after: "", gone: true },
      });
  return { edits, problems };
}
