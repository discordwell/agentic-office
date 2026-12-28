// What a new chart of a workbook draws, held against the table it reads: the last row of the list left out, the list's own
// total drawn as one more bar, names that stand beside its figures and under none of its bars, a key that says "Series1",
// a title that names another column than the one drawn, and figures of two kinds on one scale, where the small ones lie flat.
import { cut, isTotal, listed, type Finding } from "@agentic-office/service/ao/check";
import { refCells, type ChartRead, type ChartSeries } from "@agentic-office/service/core/charts";
import { isFilled } from "@agentic-office/service/core/regions";
import type { CellModel, ChartModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import type { XmlTokens } from "@agentic-office/service/core/xml";
import { formatA1 } from "@agentic-office/types";
import { chartAt, partOf } from "./book-charts.ts";
import { codeOf } from "@agentic-office/service/ao/found";
import { heldAt, LABELLED, lineOf, readsHeading, words, type Line } from "./chart-heading.ts";
import type { BookLook } from "./parts.ts";

interface Drawn {
  readonly series: ChartSeries;
  readonly values: Line;
  readonly labels: Line | null;
}
/** A chart whose series each read one line of cells, all along the same places of one sheet. */
interface Chart {
  readonly book: WorkbookModel;
  /** The sheet the chart stands on. */
  readonly on: SheetModel;
  readonly read: ChartRead;
  readonly t: XmlTokens;
  readonly drawn: readonly [Drawn, ...Drawn[]];
  /** The one line of labels its series share; null for none. */
  readonly labels: Line | null;
}
interface Said {
  readonly what: string;
  readonly seen: string;
  readonly fix: string;
  readonly rank: Finding["rank"];
}

/** A chart of fewer points than this may be meant for them alone. */
const POINTS = 3;

function chartOf(book: WorkbookModel, on: SheetModel, t: XmlTokens, read: ChartRead): Chart | null {
  const all = read.series.flatMap((series): Drawn[] => {
    const values = LABELLED.test(read.plots[series.plot]?.local ?? "") ? lineOf(book, series.values.ref) : null;
    return values === null ? [] : [{ series, values, labels: lineOf(book, series.categories.ref) }];
  });
  const [first, ...more] = all;
  if (first === undefined || all.length < read.series.length) return null;
  const { of, down, from, to } = first.values;
  const alike = ({ values: v }: Drawn): boolean => v.of.sheet === of.sheet && v.down === down && v.from === from && v.to === to;
  if (to - from + 1 < POINTS || !more.every(alike)) return null;
  const { labels } = first;
  const along = labels !== null && labels.of.sheet === of.sheet && labels.down === down && labels.from === from && labels.to === to;
  return { book, on, t, read, drawn: [first, ...more], labels: along ? labels : null };
}

const cellAt = ({ of, down }: Line, i: number): CellModel | undefined => (down ? of.sheet.cells.get(i, of.area.left) : of.sheet.cells.get(of.area.top, i));
const isHidden = ({ of, down }: Line, i: number): boolean => (down ? of.sheet.rows.get(i) : of.sheet.cols.get(i))?.hidden === true;
/** The cells of a line from one place to another, with the sheet's name where the chart stands on another. */
const cellsOf = ({ on }: Chart, { of, down }: Line, from: number, to = from): string =>
  formatA1(down ? { ...of.area, top: from, bottom: to } : { ...of.area, left: from, right: to }, of.sheet === on ? null : of.sheet.name);

const SUMS = /^=?\s*(?:SUM|SUBTOTAL)\(/iu;
/** A row or column that is no entry of the list, and ends it: a total, an average, a target, a note. */
const ENDS = /^(?:grand |sub-?\s?)?totals?\b|^(?:sum|average|mean|median|all|overall|target|budget|forecast|plan|note|source)\b/iu;
/** The entry of those that belong nowhere, left out on purpose as well. */
const NOWHERE = /^(?:other|others|unknown|none|not |no |n\/a|blank)\b/iu;

/** The place of a line holds the total of the others that are drawn. */
function isTotalOf(line: Line, labels: Line, at: number): boolean {
  const label = heldAt(labels, at);
  if (!/^(?:grand |overall )?totals?\b|\btotals?$/iu.test(String(label ?? "").trim())) return false;
  const cell = cellAt(line, at);
  return (cell?.input.kind === "formula" && SUMS.test(cell.input.text)) || isSumOf(line, line.to - 1, at);
}
/** The figure at one place is the sum of those from the line's first place to another. */
function isSumOf(line: Line, to: number, at: number): boolean {
  const own = heldAt(line, at);
  const sum = Array.from({ length: to - line.from + 1 }, (_, i) => heldAt(line, line.from + i)).reduce<number>((a, v) => a + (typeof v === "number" ? v : 0), 0);
  return typeof own === "number" && own !== 0 && Math.abs(own - sum) <= Math.abs(own) * 0.002;
}
/** The place after a line is reckoned from what the line holds, as the year's sum after its months, or how the last one differs from the first. */
function isReckoned(line: Line, at: number): boolean {
  if (isSumOf(line, line.to, at)) return true;
  // A running balance reads the one place before its own, and belongs to the list.
  const read = (cellAt(line, at)?.formula?.refs ?? []).map((ref) => {
    if ((ref.kind !== "cell" && ref.kind !== "range") || ref.sheet !== null) return 0;
    const { range } = ref;
    const [across, along] = line.down ? [[range.left, range.right], [range.top, range.bottom]] as const : [[range.top, range.bottom], [range.left, range.right]] as const;
    const own = line.down ? line.of.area.left : line.of.area.top;
    return across[0] > own || across[1] < own ? 0 : Math.max(0, Math.min(along[1], line.to) - Math.max(along[0], line.from) + 1);
  });
  return read.reduce((a, n) => a + n, 0) > 1;
}

const bare = (s: string): string => s.toLowerCase().replaceAll(/[^\p{L}\p{N}%]+/gu, " ").trim();
const plain = (s: string): string => bare(s.replaceAll(/\([^)]*\)/gu, " "));
/** Whether a chart's title says a label's words. */
const saysIn = (c: Chart, label: unknown): boolean => { const said = bare(String(label ?? "")); return said !== "" && ` ${bare(c.read.title?.text ?? "")} `.includes(` ${said} `); };

/** "Costs by kind and in total": the total is meant to be drawn. */
const WITH_TOTAL = /(?:(?<!\p{L})(?:and|with|plus|beside)|[&+]) (?:(?:the|their|its|in) )*(?:grand )?(?:totals?|sum|all)(?!\p{L})/iu;

const shown = (v: string | number | null): string => `"${cut(String(v ?? ""))}"`;

function totalDrawn(c: Chart): Said | null {
  const { labels, drawn: [{ values, series }] } = c;
  if (labels === null || WITH_TOTAL.test(c.read.title?.text ?? "") || !c.drawn.every((d) => isTotalOf(d.values, labels, values.to))) return null;
  const kind = c.read.plots[series.plot]?.local ?? "";
  const as = /pie|doughnut/iu.test(kind) ? "slice" : kind.startsWith("bar") ? "bar" : "point";
  return {
    what: "total drawn",
    seen: `it draws the total of its list, ${shown(heldAt(labels, values.to))} (${cellsOf(c, values, values.to)}), as one more ${as} beside what it adds up`,
    fix: `Read its values from ${listed(c.drawn.map((d) => cellsOf(c, d.values, values.from, values.to - 1)))} and its labels from ${cellsOf(c, labels, values.from, values.to - 1)}`,
    rank: 2,
  };
}

/** A month, a day or a year, whose figures may not be whole yet: a chart leaves that out on purpose. */
const TIME = /\d|^(?:jan|feb|mar|apr|may|june?|july?|aug|sept?|oct|nov|dec)(?:\p{L}*)$|^(?:mon|tue|wed|thu|fri|sat|sun)\p{L}*$|\b(?:so far|to date)\b/iu;

function lastLeftOut(c: Chart): Said | null {
  const { labels, drawn: [{ values }] } = c;
  const next = values.to + 1;
  if (labels === null || isHidden(values, next)) return null;
  const [label, last] = [heldAt(labels, next), heldAt(labels, values.to)];
  if (!words(label) || !words(last) || [TIME, ENDS, NOWHERE].some((x) => x.test(label.trim())) || (values.down && isTotal(values.of.sheet, next))) return null;
  if (!c.drawn.every((d) => typeof heldAt(d.values, next) === "number" && cellAt(d.values, next)?.input.kind === cellAt(d.values, values.to)?.input.kind)) return null;
  // One place alone is left: under it the list ends, or its total stands.
  const after = heldAt(labels, next + 1);
  const under = cellAt(values, next + 1);
  const isEnd = after === null ? !isFilled(under) || under?.input.kind === "formula" : ENDS.test(String(after).trim());
  // It begins right under the heading, so it is no window of the last few.
  const isWhole = values.from === 1 || typeof heldAt(values, values.from - 1) !== "number";
  const n = values.to - values.from + 1;
  const figures = Array.from({ length: n + 1 }, (_, i) => Number(heldAt(values, values.from + i)));
  const isTop = n % 5 === 0 && figures.every((v, i) => i === 0 || v <= (figures[i - 1] ?? v));
  // "Costs without the new roof", and one that would leave the others flat.
  const isMeant = saysIn(c, label) && !figures.some((_, i) => i < n && saysIn(c, heldAt(labels, values.from + i)));
  const isGiant = (figures[n] ?? 0) > figures.slice(0, n).reduce((a, v) => a + Math.abs(v), 0);
  if (!isEnd || !isWhole || isTop || isMeant || isGiant || c.drawn.some((d) => isReckoned(d.values, next))) return null;
  return {
    what: "last left out",
    seen: `it leaves out the last ${values.down ? "row" : "column"} of its list, ${shown(label)} (${cellsOf(c, values, next)})`,
    fix: `Read its values from ${listed(c.drawn.map((d) => cellsOf(c, d.values, values.from, next)))} and its labels from ${cellsOf(c, labels, values.from, next)}`,
    rank: 1,
  };
}

const isDay = (book: WorkbookModel, cell: CellModel | undefined): boolean => cell !== undefined && /[dmy]/iu.test((book.styles.xf(cell.xf)?.code ?? "").replaceAll(/"[^"]*"|\[[^\]]*\]|\\./gu, ""));

/** The line of names beside the figures: the nearest to the table's edge that has another word, or day, at each place. */
function namesBeside(book: WorkbookModel, { of, down, from, to }: Line): Line | null {
  const edge = down ? of.area.left : of.area.top;
  for (let k = 1; k < edge; k++) {
    const area = down ? { ...of.area, left: k, right: k } : { ...of.area, top: k, bottom: k };
    const line: Line = { of: { ...of, area }, down, from, to };
    const held = Array.from({ length: to - from + 1 }, (_, i) => ({ v: heldAt(line, from + i), cell: cellAt(line, from + i) }));
    if (held.every(({ v, cell }) => words(v) || (typeof v === "number" && isDay(book, cell))) && new Set(held.map(({ v }) => v)).size === held.length) return line;
  }
  return null;
}

function noNames(c: Chart): Said | null {
  if (c.read.series.some((s) => s.categories.ref !== null || s.categories.points.length > 0)) return null;
  const across = c.read.axes.find((a) => a.kind !== "value");
  const { values, series } = c.drawn[0];
  const round = /pie|doughnut/iu.test(c.read.plots[series.plot]?.local ?? "");
  if (round ? c.read.legend === null : across === undefined || across.deleted) return null;
  const names = namesBeside(c.book, values);
  if (names === null) return null;
  const [one, two] = [heldAt(names, values.from), heldAt(names, values.from + 1)];
  const said = words(one) && words(two) ? `, not ${shown(one)}, ${shown(two)}, …` : "";
  return {
    what: "no names",
    seen: `it has no names ${round ? "for its slices: its key says" : "along its axis:"} 1, 2, 3, …${round ? "" : " stand there"}${said}`,
    fix: `Read its labels from ${cellsOf(c, names, values.from, values.to)} (openpyxl: \`chart.set_categories\`)`,
    rank: 1,
  };
}

function noKey(c: Chart): Said | null {
  if (c.read.legend === null || c.read.series.length < 2 || /<(?:\w+:)?legendEntry\b/u.test(c.t.source)) return null;
  const bare = c.drawn.flatMap(({ series, values }, i) => (series.name === null || series.name.text.trim() === "" ? [{ values, n: i + 1 }] : []));
  if (bare.length === 0) return null;
  const heads = bare.map(({ values }) => ({ values, head: values.from > 1 ? heldAt(values, values.from - 1) : null }));
  const cells = heads.flatMap(({ values, head }) => (words(head) ? [`${cellsOf(c, values, values.from - 1)} (${shown(head)})`] : []));
  return {
    what: "no key",
    seen: `its key says ${listed(bare.map(({ n }) => `"Series${n}"`))}, as ${bare.length === 1 ? "that series has" : "those series have"} no name`,
    fix: cells.length === bare.length ? `Name ${bare.length === 1 ? "it" : "them"} by ${listed(cells)}` : `Give ${bare.length === 1 ? "it a name" : "each a name"}`,
    rank: 1,
  };
}

const LONG = 4;
/** Whether what is drawn is each figure's share of that other column: "How the costs divide". */
function isShareOf({ book }: Chart, { values }: Drawn, other: Line): boolean {
  const cell = cellAt(values, values.from);
  const [at, formula] = [cellAt(other, values.from)?.at, cell?.formula];
  return at !== undefined && cell !== undefined && codeOf(book, cell).includes("%") && formula?.stored.includes("/") === true && formula.refs.some((r) => r.kind === "cell" && r.sheet === null && r.range.top === at.row && r.range.left === at.col);
}

/** The title says the heading of another column of figures of the table, and nothing of those drawn. */
function titleOfOther(c: Chart): Said | null {
  const { values } = c.drawn[0];
  const title = plain(c.read.title?.text ?? "");
  const head = values.from - 1;
  if (title === "" || head < 1) return null;
  const at = (k: number): Line => ({ ...values, of: { ...values.of, area: values.down ? { ...values.of.area, left: k, right: k } : { ...values.of.area, top: k, bottom: k } } });
  const place = (l: Line): number => (l.down ? l.of.area.left : l.of.area.top);
  const own = new Set(c.drawn.map((d) => place(d.values)));
  // "Units sold each month" says well what the columns of the months hold, beside the "Sold" that adds them up.
  if (own.size > 1) return null;
  const first = Math.min(...own);
  const columns: number[] = [first];
  for (let k = first - 1; k >= 1 && words(heldAt(at(k), head)); k--) columns.unshift(k);
  for (let k = first + 1; words(heldAt(at(k), head)) || own.has(k); k++) columns.push(k);
  const says = (k: number): string => plain(String(heldAt(at(k), head) ?? ""));
  const drawn = [...c.drawn.map((d) => plain(d.series.name?.text ?? "")), ...columns.filter((k) => own.has(k)).map(says)];
  const stem = (w: string): string => w.replace(/(?:ies|es|s|y)$/u, "");
  const told = new Set(title.split(" ").map(stem));
  if (drawn.some((d) => d === "" || d.split(" ").some((w) => told.has(stem(w))))) return null;
  const others = columns.filter((k) => !own.has(k) && says(k).length >= LONG && typeof heldAt(at(k), values.from) === "number" && new RegExp(`(?<!(?:by|per|against|vs|and|for|from|with|to) )(?<![\\p{L}\\p{N}])${says(k)}(?![\\p{L}\\p{N}])`, "u").test(title));
  const [other, ...more] = others;
  if (other === undefined || more.length > 0) return null;
  const line = at(other);
  if (c.drawn.every((d) => isShareOf(c, d, line))) return null;
  return {
    what: "title of another",
    seen: `its title says ${shown(heldAt(line, head))}, and it draws ${listed(c.drawn.map((d) => `${shown(d.series.name?.text ?? "")} (${cellsOf(c, d.values, values.from, values.to)})`))}`,
    fix: `Read its values from ${cellsOf(c, line, values.from, values.to)}, or say in its title what it draws`,
    rank: 1,
  };
}

/** The part of the highest figure under which a line or a bar is not to be told from the axis. */
const FLAT = 0.01;
/** What the figures are, by their format or their heading: money, shares, or neither. */
function kindOf({ series }: Drawn): "money" | "share" | "count" {
  const signs = `${series.values.formatCode ?? ""} ${series.name?.text ?? ""}`;
  return /%/u.test(signs) ? "share" : /[£$€]/u.test(signs.replaceAll(/\[\$-[^\]]*\]|\$(?=[A-Z])/gu, "")) ? "money" : "count";
}

function flat(c: Chart): Said | null {
  const of = c.drawn.filter((d) => d.series.plot === 0).map((d) => ({ d, most: Math.max(...d.series.values.points.map((v) => (typeof v === "number" ? Math.abs(v) : 0))) }));
  const top = of.toSorted((a, b) => b.most - a.most)[0];
  if (top === undefined || c.read.plots[0]?.stack != null || /pie|doughnut|radar/iu.test(c.read.plots[0]?.local ?? "")) return null;
  const low = of.filter(({ d, most }) => most > 0 && most < top.most * FLAT && kindOf(d) !== kindOf(top.d));
  const [one, ...more] = low;
  if (one === undefined || more.length > 0) return null;
  const name = ({ d }: { d: Drawn }): string => shown(d.series.name?.text ?? "");
  const n = (v: number): string => v.toLocaleString("en-GB", { maximumFractionDigits: 2 });
  return {
    what: "flat",
    seen: `${name(one)} goes to ${n(one.most)} and ${name(top)} to ${n(top.most)} on one scale, so ${name(one)} lies flat on the axis`,
    fix: `Draw ${name(one)} against a second axis, or in a chart of its own`,
    rank: 1,
  };
}

const LOOKS = [lastLeftOut, totalDrawn, noNames, noKey, titleOfOther, flat];

/** The cells a chart draws, by which it is known in both files. */
const cellsIn = (c: ChartModel): string => c.series.map((s) => s.values ?? "").join(" ");

export function chartReads({ was, now }: Pick<BookLook, "was" | "now">): Finding[] {
  const had = new Set(was?.model.sheets.flatMap((s) => s.charts.map(cellsIn)));
  return now.model.sheets.filter((s) => s.state === "visible").flatMap((sheet) =>
    sheet.charts.filter((c) => !had.has(cellsIn(c))).flatMap((c): Finding[] => {
      const x = partOf(now.doc, now.model, c);
      const chart = x === null || readsHeading(x.read, now.model) !== null ? null : chartOf(now.model, sheet, x.t, x.drawn);
      const at = chartAt(sheet, c, c.at ?? undefined);
      return chart === null ? [] : LOOKS.flatMap((look): Finding[] => {
        const said = look(chart);
        return said === null ? [] : [{ key: `chart ${said.what} ${at}`, at, seen: said.seen, fix: said.fix, rank: said.rank }];
      });
    }),
  );
}
