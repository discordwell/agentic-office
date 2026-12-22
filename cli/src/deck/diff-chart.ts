// A chart's lines compared with the base: its words (title, an axis title, a category, a series' name) are
// doc.edit on the chart, as the typed tools change them; its values are deck.chart, each changed series sent
// whole, a series gone removed, a new one added, their lines' new order, and a new `number format:` in the same op; a
// series that stays keeps its look (chart-series.ts). A category more or fewer, moved, or renamed in a save that
// changes values sends the list whole with every series, so names and values are written together or not at all.
import {
  chartNumber,
  formatsOf,
  nbsp,
  noNumberWhy,
  oneLine,
  plainOf,
  type ChartNode,
  type SeriesNode,
} from "@agentic-office/service/ao/deck";
import { formatKind } from "@agentic-office/service/core/sml";
import { seriesMoved, seriesPairs } from "./chart-series.ts";
import { beforeAfter, change, q, type Change, type Problem } from "./change.ts";

interface ChartCtx {
  readonly file: string;
  readonly slide: string;
  readonly chart: string;
  /** What the chart answers to in an op's expect: its name in the file. */
  readonly expect: string;
  /** Its alt text before the save, which a chart's word edit counts among its texts, last. */
  readonly alt: string;
}

/** A value as written, `%` a hundredth when the read showed `%`; null for a point with no value, undefined for no number. */
export function valueOf(s: string, percent: boolean): number | null | undefined {
  const v = chartNumber(s);
  if (v == null) return v;
  return v.percent && percent ? v.n / 100 : v.n;
}

/**
 * Whether a `%` written on a series' values is a hundredth: the chart's own number format scales by 100, as `0%` does
 * and `0"%"` does not; with no `number format:` line, its values drawn with a `%`.
 */
export function hundredths(c: ChartNode, s: SeriesNode): boolean {
  const own = c.numberFormat === null ? null : formatsOf(c.numberFormat.text).own;
  return own === null
    ? s.values.some((v) => v.trim().endsWith("%"))
    : formatKind(own) === "percent";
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

type Item = "title" | "axis" | "series" | "category" | "label";

const countOf = (text: string, part: string): number => {
  let n = 0;
  for (let at = text.indexOf(part); at >= 0; at = text.indexOf(part, at + 1)) n++;
  return n;
};

/**
 * Which of the chart's equal words an edit names: doc.edit reads a chart's texts as one text, a line each, in the
 * view's order (title, axis titles, series names, categories, data labels' own words), then its alt text; absent
 * when the words occur once.
 */
function occurrenceOf(
  c: ChartCtx,
  b: ChartNode,
  kind: Item,
  index: number,
  words: string,
): number | undefined {
  const items = [
    ...(b.title === null ? [] : [{ kind: "title", index: 0, text: b.title.text }]),
    ...b.axes.map((a, i) => ({ kind: "axis", index: i, text: a.text })),
    ...b.series.map((s, i) => ({ kind: "series", index: i, text: s.name })),
    ...(b.categories?.list ?? []).map((x, i) => ({ kind: "category", index: i, text: x })),
    ...b.labels.map((l, i) => ({ kind: "label", index: i, text: l.text })),
    { kind: "alt", index: 0, text: c.alt },
  ].filter((x) => x.text !== "");
  if (countOf(items.map((x) => x.text).join("\n"), words) < 2) return undefined;
  const k = items.findIndex((x) => x.kind === kind && x.index === index);
  const before = items
    .slice(0, Math.max(0, k))
    .map((x) => `${x.text}\n`)
    .join("");
  return countOf(before + words, words);
}

function wordEdit(
  c: ChartCtx,
  line: number,
  before: string,
  after: string,
  what: string,
  occurrence?: number,
): Change {
  return change(
    { file: c.file, line },
    `{${c.chart}} ${what}: ${beforeAfter(before, after)}`,
    "doc.edit",
    {
      anchor: c.chart,
      // A chart's words read ↵ and ⇥ as a paragraph's do, but take ⍽ as written.
      expect: nbsp(before),
      replace: nbsp(after),
      ...(occurrence === undefined ? {} : { occurrence }),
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
  const [bt, nt] = [base.title, now.title];
  if (bt !== null && nt !== null && bt.text !== nt.text) {
    if (bt.text === "")
      problems.push({
        at: { file: c.file, line: nt.line },
        why: `{${c.chart}} has no title to change: a chart takes a title when it is made, so leave its line empty or make a new chart with one`,
      });
    else
      out.push(
        wordEdit(c, nt.line, bt.text, nt.text, "title", occurrenceOf(c, base, "title", 0, bt.text)),
      );
  }
  for (const a of now.axes) {
    const k = base.axes.findIndex((x) => x.axis === a.axis);
    const b = base.axes[k];
    if (b !== undefined && b.text !== a.text)
      out.push(
        wordEdit(
          c,
          a.line,
          b.text,
          a.text,
          `${a.axis} axis title`,
          occurrenceOf(c, base, "axis", k, b.text),
        ),
      );
  }
  const [bc, nc] = [base.categories, now.categories];
  if (bc !== null && nc !== null && !catsWhole(base, now))
    bc.list.forEach((x, i) => {
      const y = nc.list[i];
      if (y !== undefined && y !== x)
        out.push(wordEdit(c, nc.line, x, y, "category", occurrenceOf(c, base, "category", i, x)));
    });
  labelWords(c, base, now, out, problems);
  unwritable(c, base, now, problems);
}

/** A new axis title line: no save makes one, so each is named. */
function unwritable(c: ChartCtx, base: ChartNode, now: ChartNode, problems: Problem[]): void {
  for (const a of now.axes.filter((x) => !base.axes.some((b) => b.axis === x.axis)))
    problems.push({
      at: { file: c.file, line: a.line },
      why: `{${c.chart}} has no ${a.axis} axis title to change, and a save adds none to a chart`,
    });
}

/** A data label's own words changed on its line; a label line added or gone is named, since no save makes one. */
function labelWords(
  c: ChartCtx,
  base: ChartNode,
  now: ChartNode,
  out: Change[],
  problems: Problem[],
): void {
  // A label line names its series as the lines name it now: a series renamed in the same save is the base's.
  const pairs = seriesPairs(base, now);
  const was = new Map(now.series.map((s, i) => [s.name, pairs[i]?.name] as const));
  const key = (l: ChartNode["labels"][number], renamed: boolean): string =>
    `${(renamed ? was.get(l.series) : undefined) ?? l.series}\u0000${l.point}`;
  const had = new Map(base.labels.map((l, i) => [key(l, false), { l, i }] as const));
  const kept = new Set(now.labels.map((l) => key(l, true)));
  for (const b of base.labels.filter((l) => !kept.has(key(l, false))))
    problems.push({
      at: { file: c.file, line: null },
      why: `{${c.chart}}'s data label "${b.text}" stays: a save changes a label's words and removes no label`,
    });
  for (const n of now.labels) {
    const b = had.get(key(n, true));
    if (b === undefined)
      problems.push({
        at: { file: c.file, line: n.line },
        why: `a data label's words change on its line; a save adds no label to a chart, so this line names no label of {${c.chart}}`,
      });
    else if (b.l.text !== n.text)
      out.push(
        wordEdit(
          c,
          n.line,
          b.l.text,
          n.text,
          "data label",
          occurrenceOf(c, base, "label", b.i, b.l.text),
        ),
      );
  }
}

/** A series' values as numbers, or why its line gives none, with what to write. */
export function numbersOf(
  s: SeriesNode,
  percent: boolean,
): { readonly values: (number | null)[] } | { readonly why: string } {
  if (s.unread !== undefined) return { why: s.unread };
  // Where a % is a hundredth, 55 beside 40% would be drawn a hundred times as high as typed.
  const signed = s.values.find((v) => chartNumber(v)?.percent === true);
  const bare = s.values.find((v) => chartNumber(v)?.percent === false && valueOf(v, false) !== 0);
  if (percent && signed !== undefined && bare !== undefined)
    return { why: `${q(bare)} has no % and ${q(signed)} has one: write every value of a series with its %, or none` };
  const values: (number | null)[] = [];
  for (const v of s.values) {
    const n = valueOf(v, percent);
    if (n === undefined) return { why: `${q(v)} ${noNumberWhy(v)}` };
    values.push(n);
  }
  return { values };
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
  const sent: { name: string; values: (number | null)[] }[] = [];
  const format = formatAsk(c, base, now, problems);
  // Values are read in the code they will be drawn in: the one this save sets, else the chart's own.
  const scales = (s: SeriesNode): boolean =>
    format === null ? hundredths(base, s) : formatKind(format) === "percent";
  now.series.forEach((s, i) => {
    const b = pairs[i];
    if (b !== undefined && b.name !== s.name)
      out.push(
        wordEdit(
          c,
          s.line,
          b.name,
          s.name,
          "series name",
          occurrenceOf(c, base, "series", base.series.indexOf(b), b.name),
        ),
      );
    const changed =
      b === undefined || catsChanged || b.values.join("\u0000") !== s.values.join("\u0000");
    if (!changed) return;
    if (s.cut || b?.cut === true) {
      problems.push({
        at: { file: c.file, line: s.line },
        why: `series "${s.name}" has more points than its line shows, so its values cannot be written from it`,
      });
      return;
    }
    const n = numbersOf(s, scales(b ?? s));
    if ("why" in n) problems.push({ at: { file: c.file, line: s.line }, why: n.why });
    else sent.push({ name: plainOf(s.name), values: n.values });
  });
  const remove = base.series.filter((b) => !pairs.includes(b)).map((b) => plainOf(b.name));
  // A new series whose line is refused stands nowhere in the order.
  const drawn = now.series.filter((s, i) => pairs[i] !== undefined || sent.some((x) => x.name === plainOf(s.name)));
  const moved = seriesMoved(base, drawn.map((s) => pairs[now.series.indexOf(s)]));
  const order = moved ? drawn.map((s) => plainOf(s.name)) : [];
  const data = sent.length > 0 || remove.length > 0 || order.length > 0;
  if (!data && format === null) return;
  const categories = catsChanged ? { categories: (now.categories?.list ?? []).map(plainOf) } : {};
  const what = [
    ...(catsChanged ? [`categories set to ${(now.categories?.list ?? []).join(" · ")}`] : []),
    ...sent.map(
      (s) =>
        `series "${oneLine(s.name)}" set to ${s.values.map((v) => (v === null ? "(empty)" : String(v))).join(" · ")}`,
    ),
    ...remove.map((r) => `series "${oneLine(r)}" removed`),
    ...(order.length === 0 ? [] : [`series put in the order ${order.map((x) => `"${oneLine(x)}"`).join(", ")}`]),
    ...(format === null ? [] : [`number format set to ${format}`]),
  ].join("; ");
  const line = data ? (now.series[0]?.line ?? now.categories?.line) : (now.numberFormat ?? now.series[0])?.line;
  out.push(
    change(
      { file: c.file, line: line ?? null },
      `{${c.chart}} ${what}`,
      "deck.chart",
      {
        chart: c.chart,
        expect: c.expect,
        series: sent,
        remove,
        colours: "series",
        ...(order.length === 0 ? {} : { order }),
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
      why: `{${c.chart}} has more categories than its line shows, so they cannot be written from it`,
    });
  else seriesOps(c, base, now, out, problems);
  return chained(out);
}

/** Word edits in an order where none writes words a later one expects ("Q2" → "Q3" before "Q1" → "Q2"). */
function chained(xs: readonly Change[]): Change[] {
  const left = [...xs];
  const out: Change[] = [];
  while (left.length > 0) {
    const k = left.findIndex(
      (x) =>
        !left.some(
          (y) =>
            y !== x &&
            y.tool === "doc.edit" &&
            x.tool === "doc.edit" &&
            y.op.expect === x.op.replace,
        ),
    );
    const [next] = left.splice(k < 0 ? 0 : k, 1);
    if (next !== undefined) out.push(next);
  }
  return out;
}
