// charts.md against its layout: a changed line edits its chart with the parts that changed, a removed line deletes
// it, and a `chart:` line, with no number or with one no chart of its heading's sheet has, adds one there.
import type { ChartItem, ChartSeriesInput } from "@agentic-office/contracts";
import type { ChartDress, ChartLegendAt, ChartLookIn } from "@agentic-office/types";
import { placesAsked, seriesColour } from "../chart-series-asks.ts";
import { endsOf, GRIDLINES, labelsAsked, settingWhy } from "../chart-settings.ts";
import { chartEntries } from "./chart-lines.ts";
import { cellsAsked } from "./chart-asked.ts";
import { parseChart } from "./chart-parse.ts";
import { lineWords, type ChartLine, type ChartParts, type ChartsLayout } from "./charts.ts";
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

/** A bar and a column chart are one chart with its bars lying or standing, so an edit turns the one into the other. */
const turns = (kind: ChartParts["kind"]): kind is "bar" | "column" => kind === "bar" || kind === "column";

interface Asked {
  readonly item: ChartItem;
  readonly look?: ChartLookIn;
}
const legendOf = (p: ChartParts): ChartLegendAt | null => (p.legend === "none" ? null : p.legend);

/** A chart's series' places, only where one stands apart from the chart's kind; a text says why they cannot be so. */
function placesOf(p: ChartParts): Pick<ChartLookIn, "places"> | string {
  const places = placesAsked(p.kind, p.series.map((s) => ({ name: s.name?.replace(/^"|"$/gu, "") ?? null, asks: s.asks })));
  if (typeof places === "string") return places;
  return places === null || places.every((x) => x.as === p.kind && !x.second) ? {} : { places };
}

/** The places a changed line asks for: every series' where one's differs, or the series are others in a chart with any apart. */
function placesChange(was: ChartParts, now: ChartParts): Pick<ChartLookIn, "places"> | string {
  const asks = (p: ChartParts): string => JSON.stringify(p.series.map((s) => [s.values, s.asks.as ?? p.kind, s.asks.second === true]));
  if (asks(was) === asks(now)) return {};
  const is = placesOf(now);
  if (typeof is === "string" || is.places !== undefined) return is;
  const apart = was.series.some((s) => s.asks.as !== undefined || s.asks.second === true);
  const all = placesAsked(now.kind, now.series);
  return apart && all !== null && typeof all !== "string" ? { places: all } : {};
}

/**
 * The legend, labels, stacking, first end, the way its bars run, values at the points and alternative text a changed
 * line asks for: a part taken off is no legend, labels next to the axis, series side by side, no values or no text; a
 * bar chart's first end taken off leaves it where it is.
 */
function lookChange(was: ChartParts, now: ChartParts, places: Pick<ChartLookIn, "places">): ChartLookIn | null {
  const legend = legendOf(now) === legendOf(was) ? {} : { legend: legendOf(now) };
  const labels = now.labels ?? "nextTo";
  const tick = labels === (was.labels ?? "nextTo") ? {} : { tickLabels: labels };
  const stack = now.stack === was.stack ? {} : { stack: now.stack };
  const first = now.firstAt === null || now.firstAt === was.firstAt ? {} : { firstAt: now.firstAt };
  const turn = now.kind === was.kind || !turns(now.kind) ? {} : { turn: now.kind };
  const alt = now.alt === lineWords(was.alt) ? {} : { alt: now.alt };
  const look = { ...legend, ...tick, ...stack, ...first, ...turn, ...labelsChange(was, now), ...alt, ...places, ...coloursOf(now, was), ...dressChange(was, now) };
  return Object.keys(look).length === 0 ? null : look;
}

/** Whether each series' points are labelled, where a changed line says other than the chart draws. */
function labelsChange(was: ChartParts, now: ChartParts): Pick<ChartLookIn, "labels" | "seriesLabels"> {
  const [had, want] = [was, now].map((p) => labelsAsked(p.labelled, p.series));
  if (had === undefined || want === undefined || JSON.stringify([had, was.labelled]) === JSON.stringify([want, now.labelled])) return {};
  const all = [had, want].every((x) => x.every((on) => on));
  if (all) return {};
  if (want.every((on) => on)) return { labels: true };
  return want.includes(true) ? { seriesLabels: want } : had.includes(true) ? { labels: false } : {};
}

const inked = (colour: string | undefined): string | null => (colour === undefined ? null : seriesColour(colour));

/** The colours a line's series ask for, where one's is not the one it has. */
function coloursOf(now: ChartParts, was: ChartParts | null): Pick<ChartLookIn, "seriesColours"> {
  const had = (values: string): string | null => inked(was?.series.find((s) => s.values === values)?.asks.colour);
  const seriesColours = now.series.map((s) => (inked(s.asks.colour) === had(s.values) ? null : inked(s.asks.colour)));
  return seriesColours.every((c) => c === null) ? {} : { seriesColours };
}

/** The gridlines, axes' ends and second axis' title a line asks for, where it says other than the chart draws. */
function dressChange(was: ChartParts | null, now: ChartParts): Pick<ChartLookIn, "dress"> {
  const ends = (key: "ends" | "secondEnds"): ChartDress => {
    const is = endsOf(now[key] ?? "auto to auto");
    return now[key] === (was?.[key] ?? null) || typeof is === "string" ? {} : { [key]: is };
  };
  const drawn = (p: ChartParts): string => p.gridlines ?? GRIDLINES[0];
  const other = was === null ? now.gridlines !== null : drawn(was) !== drawn(now);
  const dress: ChartDress = {
    ...(other ? { gridlines: now.gridlines ?? GRIDLINES[0] } : {}),
    ...ends("ends"),
    ...ends("secondEnds"),
    ...(now.second === lineWords(was?.second ?? null) ? {} : { axisTitles: { second: now.second } }),
  };
  return Object.keys(dress).length === 0 ? {} : { dress };
}

/** Why a chart of the line's kind has none of what one of its parts sets; null where each can be. */
function unmet(p: ChartParts): string | null {
  const second = p.series.some((s) => s.asks.second === true);
  const asked = [
    ...(p.gridlines === null ? [] : (["gridlines"] as const)),
    ...(p.ends === null ? [] : (["value axis"] as const)),
    ...(p.secondEnds === null ? [] : (["second value axis"] as const)),
    ...(p.second === null ? [] : (["second value axis title"] as const)),
  ];
  const why = asked.map((key) => settingWhy(p.kind, second, key)).find((x) => x !== null);
  const colour = p.series.map((s) => s.asks.colour).find((c) => c !== undefined && (p.kind === "pie" || seriesColour(c) === null));
  if (why != null) return why;
  if (colour === undefined) return null;
  return p.kind === "pie" ? "a pie draws each slice in a colour of its own, not its series in one" : `"${colour}" is no colour: write six hex digits, or a theme colour such as accent1`;
}

function editItem(n: number, was: ChartParts, now: ChartParts, expect: string): Asked | string | null {
  const places = placesChange(was, now);
  const why = typeof places === "string" ? places : unmet(now);
  if (typeof places === "string" || why !== null) return why ?? null;
  const item: { -readonly [K in keyof ChartItem]?: ChartItem[K] } = { edit: n, expect };
  // An `at` taken off leaves the chart where it is.
  if (now.at !== null && now.at !== was.at) item.at = now.at;
  if (now.title !== lineWords(was.title)) item.title = now.title;
  if (now.categories !== was.categories) item.categories = now.categories;
  if (JSON.stringify(seriesOf(now)) !== JSON.stringify(seriesOf(was))) item.series = seriesOf(now);
  const titles = { categories: lineWords(was.axes?.categories ?? null), values: lineWords(was.axes?.values ?? null) };
  const asked = now.axes ?? { categories: null, values: null };
  if (asked.categories !== titles.categories || asked.values !== titles.values) item.axes = asked;
  if (now.numberFormat !== was.numberFormat) item.numberFormat = now.numberFormat;
  const look = lookChange(was, now, places);
  if (look !== null) return { item, look };
  return Object.keys(item).length === 2 ? null : { item };
}

function addItem(p: ChartParts): Asked | string {
  const places = placesOf(p);
  const why = typeof places === "string" ? places : unmet(p);
  if (typeof places === "string" || why !== null) return why ?? "";
  const want = labelsAsked(p.labelled, p.series);
  const look = {
    ...places,
    ...coloursOf(p, null),
    ...dressChange(null, p),
    ...(p.legend === null ? {} : { legend: legendOf(p) }),
    ...(p.labels === null ? {} : { tickLabels: p.labels }),
    ...(p.stack === null ? {} : { stack: p.stack }),
    ...(p.firstAt === null ? {} : { firstAt: p.firstAt }),
    ...(p.series.some((s) => s.asks.labels !== undefined) ? { labels: false, seriesLabels: want } : p.labelled ? { labels: true } : {}),
    ...(p.alt === null ? {} : { alt: p.alt }),
  };
  const item: ChartItem = {
    add: p.kind,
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

/** Why a changed line's kind is not written, with the ways on; null for the chart's own kind or its bars turned. */
function keptKind(was: ChartParts, now: { readonly n: number; readonly parts: ChartParts }): string | null {
  const { n, parts } = now;
  if (parts.kind === was.kind || (turns(was.kind) && turns(parts.kind))) return null;
  const axes = parts.kind === "pie" && (parts.axes !== null || parts.numberFormat !== null);
  return `chart ${n} is a ${was.kind} chart, and a save turns only a column chart into a bar chart or back: write \`${was.kind}\` again, or \`chart:\` for \`chart ${n}:\`${axes ? " and no `axes` or `values as`, which a pie has not," : ","} to draw the ${parts.kind} chart as a new one in its place`;
}

/** A numbered line's edit of its chart, or why it is none. */
function changed(
  sheet: string,
  was: ChartLine,
  now: { readonly n: number; readonly parts: ChartParts },
  at: { readonly line: number; readonly from: SheetEdit["from"] },
  out: { readonly edits: SheetEdit[]; readonly problems: Problem[] },
): void {
  const text = at.from.after;
  if (was.parts === null) return;
  const kept = keptKind(was.parts, now);
  if (kept !== null) {
    out.problems.push({ file: PATH, line: at.line, text, why: kept });
    return;
  }
  const asked = editItem(now.n, was.parts, now.parts, expectOf(was));
  if (typeof asked === "string") out.problems.push({ file: PATH, line: at.line, text, why: asked });
  else if (asked !== null) out.edits.push({ kind: "chart", sheet, ...asked, from: at.from });
}

export function chartsEdits(
  base: ChartsLayout,
  text: string,
): { readonly edits: SheetEdit[]; readonly problems: Problem[] } {
  const edits: SheetEdit[] = [];
  const problems: Problem[] = [];
  const seen = new Set<string>();
  const first = new Map<string, number>();
  for (const { sheet, text: t, lines } of chartEntries(text)) {
    const [line = 0] = lines;
    const n = /^chart (\d+):/u.exec(t)?.[1];
    const above = n === undefined ? undefined : first.get(`${sheet}!${n}`);
    if (above !== undefined) {
      const why = `line ${above} is chart ${n}'s already, and a chart has one line: change that one, or write \`chart:\` for \`chart ${n}:\` to add a chart of its own`;
      problems.push({ file: PATH, line, text: t, why, second: true });
      continue;
    }
    if (n !== undefined) first.set(`${sheet}!${n}`, line);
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
      seen.add(`${sheet}!${n ?? ""}`);
      problems.push({ file: PATH, line, text: t, why: parsed });
      continue;
    }
    const key = `${sheet}!${parsed.n ?? ""}`;
    const was = base.lines.get(key);
    seen.add(key);
    const parts = cellsAsked(parsed.parts, { n: was === undefined ? null : parsed.n, was: was?.parts ?? null, tables: base.tables(sheet) });
    if (typeof parts === "string") {
      problems.push({ file: PATH, line, text: t, why: parts });
      continue;
    }
    const from = { file: PATH, lines, before: was?.text ?? "", after: t };
    // A number no chart of the sheet has is a new chart typed as the lines of standing ones look.
    if (parsed.n === null || was === undefined) {
      const added = addItem(parts);
      if (typeof added === "string") problems.push({ file: PATH, line, text: t, why: added });
      else edits.push({ kind: "chart", sheet, ...added, from });
      continue;
    }
    changed(sheet, was, { n: parsed.n, parts }, { line, from }, { edits, problems });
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
