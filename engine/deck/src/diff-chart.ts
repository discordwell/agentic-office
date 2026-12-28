// A chart's lines compared with the base: its words (title, an axis title, a category, a series' name) are
// doc.edit on the chart, as the typed tools change them; its values are deck.chart, each changed series sent
// whole, a series gone removed, a new one added, their lines' new order, and a new `number format:` in the same op; a
// series that stays keeps its look, and series led on to new data keep theirs at their places (chart-series.ts). A category more or fewer, moved, or renamed in a save that
// changes values sends the list whole with every series, so names and values are written together or not at all.
import {
  formatsOf,
  nbsp,
  oneLine,
  plainOf,
  type ChartNode,
  type SeriesNode,
  wordsIn,
} from "@agentic-office/service/ao/deck";
import { hundredths, isPercent, keptIn, numbersOf } from "./chart-points.ts";
import { ledOn, looksSaid, namesAlike, seriesMoved, seriesPairs } from "./chart-series.ts";
import { beforeAfter, change, q, type At, type Change, type Problem } from "./change.ts";
import { titleWordsOf } from "./diff-chart-dress.ts";
import { pointsSaid } from "./chart-said.ts";
import { typedFormat } from "./typed-format.ts";

/** Where a chart's points stand as they are now: in its file of points where that was changed, else on line `line`. */
const pointsAt = (c: ChartCtx, now: ChartNode, line: number | null): At => now.rows ?? { file: c.file, line };

interface ChartCtx {
  readonly file: string;
  readonly slide: string;
  readonly chart: string;
  /** What the chart answers to in an op's expect: its name in the file. */
  readonly expect: string;
}

/**
 * The code a changed `number format:` line asks for: one, which the save writes on all the chart draws its values;
 * General for a line deleted, which the folder shows as no line.
 */
function formatAsk(
  c: ChartCtx,
  base: ChartNode,
  now: ChartNode,
  problems: Problem[],
): string | null {
  const line = now.numberFormat;
  if (line === null) return base.numberFormat === null ? null : "General";
  if (line.text === (base.numberFormat?.text ?? "General")) return null;
  const f = formatsOf(line.text);
  if (f.own !== "" && f.parts.length === 0) return f.own;
  problems.push({
    at: { file: c.file, line: line.line },
    why: `a save sets one number format on {${c.chart}}'s values, value axis and data labels: write one code, as \`number format: #,##0\``,
  });
  return null;
}

/** Other words in the text of the chart at `place` (core/charts texts.ts). */
function wordEdit(
  c: ChartCtx,
  at: At | number,
  before: string,
  after: string,
  what: string,
  place: string,
): Change {
  return change(
    typeof at === "number" ? { file: c.file, line: at } : at,
    `{${c.chart}} ${what}: ${beforeAfter(before, after)}`,
    "doc.edit",
    {
      anchor: c.chart,
      // A chart's words read ↵ and ⇥ as a paragraph's do, but take ⍽ as written; a * that opens no mark is one.
      expect: nbsp(wordsIn(before)),
      replace: nbsp(wordsIn(after)),
      place,
    },
    [c.chart],
    c.slide,
  );
}

function words(
  c: ChartCtx,
  base: ChartNode,
  now: ChartNode,
  out: Change[],
  problems: Problem[],
): void {
  const [bt, nt] = [titleWordsOf(base.title), titleWordsOf(now.title)];
  if (bt !== null && nt !== null && bt !== nt)
    out.push(wordEdit(c, now.title?.line ?? 0, bt, nt, "title", "title"));
  for (const a of now.axes) {
    const b = titleWordsOf(base.axes.find((x) => x.axis === a.axis));
    if (b !== null && titleWordsOf(a) !== null && b !== a.text)
      out.push(wordEdit(c, a.line, b, a.text, `${a.axis} axis title`, `${a.axis} axis title`));
  }
  const [bc, nc] = [base.categories, now.categories];
  if (bc !== null && nc !== null && !catsWhole(base, now))
    bc.list.forEach((x, i) => {
      const y = nc.list[i];
      if (y !== undefined && y !== x)
        out.push(wordEdit(c, pointsAt(c, now, nc.line), x, y, "category", `category ${i + 1}`));
    });
  labelWords(c, base, now, out, problems);
}

type Label = ChartNode["labels"][number];

/** A data label's own words changed on its line; a label line added or gone is named, since no save makes one. */
function labelWords(
  c: ChartCtx,
  base: ChartNode,
  now: ChartNode,
  out: Change[],
  problems: Problem[],
): void {
  // A label line names its series as the lines name it now, of two so named the one it stands under: a series renamed in
  // the same save is the base's. Lines that all name labels the chart has, left as they were while its series were led
  // on, name them as they stood.
  const pairs = seriesPairs(base, now);
  const under = ({ series }: ChartNode, l: Label): number =>
    Math.max(series.findLastIndex((s) => s.name === l.series && s.line < l.line), series.findIndex((s) => s.name === l.series));
  const led = ledOn(base, now) && now.labels.every((l) => base.labels.some((b) => b.series === l.series && b.point === l.point));
  /** The label's place among the chart's texts, by the base's series. */
  const placeOf = (l: Label, isNow: boolean): string => {
    const pair = isNow && !led ? pairs[under(now, l)] : undefined;
    return `series ${(pair === undefined ? under(base, l) : base.series.indexOf(pair)) + 1} label ${l.point}`;
  };
  const had = new Map(base.labels.map((l) => [placeOf(l, false), l] as const));
  const kept = new Set(now.labels.map((l) => placeOf(l, true)));
  for (const b of base.labels.filter((l) => !kept.has(placeOf(l, false))))
    problems.push({
      at: { file: c.file, line: null },
      why: `{${c.chart}}'s data label "${b.text}" stays: a save changes a label's words and removes no label`,
    });
  for (const n of now.labels) {
    const b = had.get(placeOf(n, true));
    if (b === undefined)
      problems.push({
        at: { file: c.file, line: n.line },
        why: `a data label's words change on its line; a save adds no label to a chart, so this line names no label of {${c.chart}}`,
      });
    else if (b.text !== n.text) out.push(wordEdit(c, n.line, b.text, n.text, "data label", placeOf(n, true)));
  }
}

/**
 * Whether the categories go as one list with the series' values, in one op that writes both or neither: where their
 * number changes, where a name moves to another place (a reorder, which renames one at a time would collide on), and
 * where names change in the save that changes values, which must stay under the names they were written beside.
 */
function catsWhole(base: ChartNode, now: ChartNode): boolean {
  const [bc, nc] = [base.categories?.list, now.categories?.list];
  if (bc === undefined || nc === undefined) return false;
  if (bc.length !== nc.length) return true;
  if (bc.every((x, i) => nc[i] === x)) return false;
  // Names that may be dates or numbers in the chart's cells, which no edit of words finds there.
  if (bc.every((x) => /\d/u.test(x))) return true;
  const moved = nc.some((y, i) => y !== bc[i] && bc.includes(y));
  const pairs = seriesPairs(base, now);
  const values = now.series.some((s, i) => {
    const b = pairs[i];
    return b === undefined || b.values.join("\u0000") !== s.values.join("\u0000");
  });
  return moved || values;
}

function seriesOps(
  c: ChartCtx,
  base: ChartNode,
  now: ChartNode,
  out: Change[],
  problems: Problem[],
): void {
  if (now.series.length === 0 && base.series.length > 0) {
    const why = "a chart holds one series at least: to take the chart out, delete all its lines";
    problems.push({ at: { file: c.file, line: now.categories?.line ?? null }, why });
    return;
  }
  const catsChanged = catsWhole(base, now);
  const pairs = seriesPairs(base, now);
  const inPlace = ledOn(base, now);
  // Where names do not tell its series apart, each is named by its place, and a new name goes with its values.
  const byPlace = !inPlace && namesAlike(base, now);
  const placeOf = (b: SeriesNode | undefined): number => (b === undefined ? -1 : base.series.indexOf(b));
  const sent: { name: string; values: (number | null)[]; kept?: (number | null)[]; keptOf?: number; format?: string; typed: readonly string[] }[] = [];
  const format = formatAsk(c, base, now, problems);
  // Values are read in the code they will be drawn in: the one this save sets, else the chart's own.
  const code = format ?? (base.numberFormat === null ? null : formatsOf(base.numberFormat.text).own);
  now.series.forEach((s, i) => {
    const b = pairs[i];
    if (b !== undefined && b.name !== s.name && !inPlace && !byPlace)
      out.push(
        wordEdit(
          c,
          pointsAt(c, now, s.line),
          b.name,
          s.name,
          "series name",
          `series ${base.series.indexOf(b) + 1} name`,
        ),
      );
    const changed =
      b === undefined || inPlace || catsChanged || b.values.join("\u0000") !== s.values.join("\u0000") || (byPlace && b.name !== s.name);
    if (!changed) return;
    if (s.cut || b?.cut === true) {
      problems.push({
        at: { file: c.file, line: s.line },
        why: `series "${s.name}" ends "and … more values", which stand for none here: write every value, one a category`,
      });
      return;
    }
    // A series led on brings its numbers along from its old place; one at its place under another name had them there.
    const same = b?.values.join("\u0000") === s.values.join("\u0000");
    const held = inPlace && !same ? (base.series.find((x) => x.name === s.name) ?? b) : b;
    const kept = keptIn(base, now, held, s);
    const percent = format === null ? hundredths(base, b ?? s) : isPercent(format);
    const n = numbersOf(s, { percent, code, kept });
    // A new series typed in per cent or in money, in a chart that draws none so, brings its own format.
    const sign = /[%$€£¥]/u.exec(s.values.join(""))?.[0];
    const drawn = sign === undefined || [base.numberFormat?.text ?? "", ...base.series.flatMap((x) => x.values)].some((x) => x.includes(sign));
    const own = b === undefined && format === null && !drawn ? typedFormat([s]) : null;
    if ("why" in n) problems.push({ at: pointsAt(c, now, s.line), why: n.why });
    else
      sent.push({
        name: plainOf(s.name),
        values: n.values,
        ...(kept.some((k) => k !== null) ? { kept } : {}),
        ...((inPlace || byPlace) && held !== undefined ? { keptOf: placeOf(held) } : {}),
        ...(own === null ? {} : { format: own }),
        typed: s.values,
      });
  });
  // Series go in place together or not at all: one refused would leave the others under names it holds.
  if (inPlace && sent.length < now.series.length) return;
  const remove = base.series.filter((b) => !pairs.includes(b)).map((b) => plainOf(b.name));
  // A new series whose line is refused stands nowhere in the order.
  const drawn = now.series.filter((s, i) => pairs[i] !== undefined || sent.some((x) => x.name === plainOf(s.name)));
  const stand = drawn.map((s) => pairs[now.series.indexOf(s)]);
  const moved = seriesMoved(base, stand);
  const order = moved ? drawn.map((s) => plainOf(s.name)) : [];
  const data = sent.length > 0 || remove.length > 0 || order.length > 0;
  if (!data && format === null) return;
  const categories = catsChanged ? { categories: (now.categories?.list ?? []).map(plainOf) } : {};
  const what = [
    ...pointsSaid(base, now, catsChanged, sent),
    ...remove.map((r) => `series "${oneLine(r)}" removed`),
    ...(order.length === 0 ? [] : [`series put in the order ${order.map((x) => `"${oneLine(x)}"`).join(", ")}`]),
    ...looksSaid(base, now),
    ...(format === null ? [] : [`number format set to ${format}`]),
  ].join("; ");
  const line = data ? (now.series[0]?.line ?? now.categories?.line) : (now.numberFormat ?? now.series[0])?.line;
  // One op sends them all, so they are written together, and where it is refused each stays as typed.
  const lines = [now.categories, ...now.series].flatMap((x) => x?.line ?? []);
  out.push(
    change(
      data ? (now.rows ?? { file: c.file, line: line ?? null, lines }) : { file: c.file, line: line ?? null },
      `{${c.chart}} ${what}`,
      "deck.chart",
      {
        chart: c.chart,
        expect: c.expect,
        series: sent.map(({ typed: _, ...x }) => x),
        remove: byPlace ? [] : remove,
        ...(inPlace ? { inPlace } : {}),
        colours: "series",
        ...(byPlace && data ? { after: stand.map((b, i) => (b === undefined ? plainOf(drawn[i]?.name ?? "") : placeOf(b))) } : {}),
        ...(order.length === 0 || byPlace ? {} : { order }),
        ...categories,
        ...(format === null ? {} : { numberFormat: format }),
      },
      [c.chart],
      c.slide,
    ),
  );
}

export function chartChanges(
  c: ChartCtx,
  base: ChartNode,
  now: ChartNode,
  problems: Problem[],
): Change[] {
  const out: Change[] = [];
  words(c, base, now, out, problems);
  if (
    base.categories?.cut === true &&
    now.categories?.list.join("·") !== base.categories.list.join("·")
  )
    problems.push({
      at: { file: c.file, line: now.categories?.line ?? null },
      why: `{${c.chart}}'s categories end "and … more categories", which stand for none here: write every one`,
    });
  else seriesOps(c, base, now, out, problems);
  return out;
}
