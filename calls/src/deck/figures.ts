// A chart's figures given as data, put on the folder's lines of it: its title, its categories and each series. A value
// that stands keeps the text the chart draws it by, and a series the look its line gives it.
import { EMPTY_POINT, listItem, oneLine } from "@agentic-office/service/ao/deck";
import { plain } from "./reworded.ts";
import { Unmade, wrote, type Claim, type Entry, type Step } from "./entries.ts";
import type { DeckChart, DeckEdit } from "./types.ts";

export interface Figures {
  /** What the chart draws now. */
  readonly chart: DeckChart;
  /** Its slide's lines, the chart's own from `from` to `to`. */
  readonly entries: Entry[];
  readonly from: number;
  readonly to: number;
  readonly step: Step;
  readonly claim: Claim;
}

type Series = DeckChart["series"][number];
type Given = Exclude<Extract<DeckEdit, { chart: string }>, { workbook: Uint8Array }>;

/** The value texts and what is said of the series behind them, on a line `series "Boats": 12 · 30 · colour accent1`. */
function partsOf(line: string): { readonly values: readonly string[]; readonly asks: string } {
  const parts = line.replace(/^\s*series "(?:[^"\\]|\\.|"(?!:))*": ?/u, "").split(" · ");
  const at = parts.findIndex((p) => /^(?:colour |as |on |data labels|and \d)/u.test(p));
  const values = at < 0 ? parts : parts.slice(0, at);
  return { values, asks: at < 0 ? "" : parts.slice(at).filter((p) => !/^and \d/u.test(p)).map((p) => ` · ${p}`).join("") };
}

function unread(given: Given): string | null {
  const { categories, series } = given;
  if (categories !== undefined && !(Array.isArray(categories) && categories.every((c) => typeof c === "string"))) return "`categories` is a list of texts.";
  if (series === undefined) return null;
  if (!Array.isArray(series) || series.length === 0) return "`series` is a list of at least one { name, values }.";
  const isSeries = (s: Partial<Series> | null): boolean =>
    typeof s?.name === "string" && Array.isArray(s.values) && s.values.every((v) => v === null || (typeof v === "number" && Number.isFinite(v)));
  return series.every(isSeries) ? null : "A series is { name, values }, its values numbers, or null for a point with none.";
}

/** The series the chart has that stands for the i-th given: of its name, else at its place where neither name is the other's. */
function stoodFor(was: readonly Series[], now: readonly Series[], i: number): number {
  const byName = was.findIndex((s) => s.name === now[i]?.name);
  if (byName >= 0) return byName;
  const there = was[i];
  return there !== undefined && !now.some((s) => s.name === there.name) ? i : -1;
}

/** Other values for a scatter's points, which stay where they stand across. */
function pointsPut({ chart, entries, from, to, step, claim }: Figures, { categories, series = [] }: Given): void {
  const same = (a: unknown, b: unknown): boolean => JSON.stringify(a) === JSON.stringify(b);
  const fits = categories === undefined || categories.length === 0;
  if (!fits || series.length !== chart.series.length || !series.every((s, i) => s.values.length === chart.series[i]?.values.length && (s.x === undefined || same(s.x, chart.series[i]?.x)) && (s.sizes === undefined || same(s.sizes, chart.series[i]?.sizes))))
    throw new Unmade("values_unfit", "The points of this chart stay where they stand across: give each of its series, in their order, as many `values` as it has.");
  const lines = entries.slice(from, to).filter((e) => e.text.trimStart().startsWith('series "'));
  series.forEach((s, i) => {
    const entry = lines[i];
    const was = chart.series[i];
    if (entry === undefined || was === undefined || (same(s.values, was.values) && s.name === was.name)) return;
    if (entry.laid !== undefined) claim(`${entry.laid.line}:text`, `the line ${entry.laid.line}`);
    const pad = /^ */u.exec(entry.text)?.[0] ?? "";
    wrote(entry, `${pad}series "${oneLine(s.name)}": ${s.values.map((v) => (v === null ? EMPTY_POINT : String(v))).join(" · ")}${partsOf(entry.text).asks}`, step);
  });
}

export function figuresPut(f: Figures, given: Given): void {
  const why = unread(given);
  if (why !== null) throw new Unmade("edit_unread", why);
  const { chart, entries, step, claim } = f;
  const isAsked = given.series !== undefined || given.categories !== undefined;
  const categories = given.categories ?? chart.categories;
  const series = given.series ?? chart.series;
  if (isAsked && chart.series.some((s) => s.x !== undefined)) return pointsPut(f, given);
  const short = series.find((s) => s.values.length !== categories.length);
  if (short !== undefined && isAsked)
    throw new Unmade("values_unfit", `The chart has ${categories.length} categories, and the series ${JSON.stringify(short.name)} ${short.values.length} values: give each series a value for each category, null for a point with none.`);
  const rest = entries.length - (f.to - f.from);
  const own = (): Entry[] => entries.slice(f.from, f.from + (entries.length - rest));
  const lineOf = (key: string): Entry | undefined => own().find((e) => e.text.trimStart().startsWith(key));
  const pad = entries[f.from]?.text.match(/^ */u)?.[0] ?? "  ";
  const write = (entry: Entry, text: string): void => {
    if (entry.laid !== undefined) claim(`${entry.laid.line}:text`, `the line ${entry.laid.line}`);
    wrote(entry, text, step);
  };
  const set = (entry: Entry | undefined, text: string): void => {
    if (entry !== undefined && entry.text !== text) write(entry, text);
  };
  if (typeof given.title === "string") set(lineOf("title:"), `${pad}title: ${plain(given.title)}`);
  else if (given.title === null && chart.title !== null) throw new Unmade("edit_unread", "A chart's title is taken out here by no `title: null`: give other words for it.");
  if (!isAsked) return;
  if (given.categories !== undefined) set(lineOf("categories:"), `${pad}categories: ${categories.map(listItem).join(" · ")}`);
  const old = own().filter((e) => e.text.trimStart().startsWith('series "'));
  let last = -1;
  const news = series.map((s, i): Entry => {
    const at = stoodFor(chart.series, series, i);
    const was = chart.series[at];
    const { values, asks } = partsOf(old[at]?.text ?? "");
    // A series as it was keeps the texts its chart draws; of one with another value each is the number itself.
    const isSame = was !== undefined && was.values.length === s.values.length && s.values.every((v, k) => v === was.values[k]);
    const shown = (v: number | null, k: number): string => (v === null ? EMPTY_POINT : isSame && (values[k] ?? "") !== "" ? (values[k] ?? "") : String(v));
    const text = `${pad}series "${oneLine(s.name)}": ${s.values.map(shown).join(" · ")}${asks}`;
    const entry = old[at];
    if (entry === undefined) return { text, by: [step] };
    if (entry.text !== text || at < last) write(entry, text);
    last = Math.max(last, at);
    return entry;
  });
  const first = old[0] === undefined ? f.to : entries.indexOf(old[0]);
  for (const e of old) entries.splice(entries.indexOf(e), 1);
  entries.splice(first, 0, ...news);
}
