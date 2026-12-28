// What fills a slide whose table of figures ends half way down. The table stays, as its rows are what a reader looks
// figures up in: a chart of one of its columns stands beside it, or, where half the width does not hold its words, its
// rows are taller. Only a table of two columns whose figures are of unlike things has cards, each figure drawn large.
import { isTotalled, type PieceNode } from "@agentic-office/service/ao/deck";
import type { Form } from "./fill-form.ts";

/** Where a slide's one table stands: its own line of the slide's file, and the foot of the slide's content area, in inches. */
export interface TableAt {
  readonly line: string;
  readonly foot: number;
  /** The slide's title, which may name the column that matters. */
  readonly title: string;
}

/** A number as a chart takes it, with one unit before or after it: 1,310, 4.5, $66,000, 12%. */
export const NUMBER: RegExp = /^([$£€]?)(-?\d[\d,]*(?:\.\d+)?)(%?)$/u;
/** A cell that is a figure, with a word of its unit at most: £4.2m, 12 days, 3.5 km, ~40; or a mark for none. */
const FIGURE = /^(?:[~<>≈+−-]*[$£€¥]?\d[\d,.  ]*(?:%|[a-z]{1,3})?(?: \p{L}+)?|[–—-]|n\/?a)$/iu;
/** "12 March" is a day, no figure of twelve. */
const DAY = /\b(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)/iu;
const YEAR = /^(?:19|20)\d\d$/u;
/** A name of a period, whose bars stand side by side as time goes by. */
const PERIOD = /^(?:Q[1-4]\b|(?:week|day|month|quarter) \d|(?:19|20)\d\d\b|(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec))/iu;

/** The least width a table is halved from, and the share of it that it keeps; the space to the chart beside it. */
const WIDE = 9;
const KEPT = 0.545;
const APART = 0.4;
/** The most a row is made high, and the least that is added to rows for their sake. */
const ROW = 1.15;
const TALLER = 0.3;
/** A cell's side margins, and how wide a letter is in ems, on the average of a face's words. */
const MARGINS = 0.2;
const LETTER = 0.52;
/** The most characters a chart's axis takes for one name. */
const NAME = 36;
/** The most rows with a figure each that read as cards. */
const CARDS = 4;

const cellsOf = (p: PieceNode): string[][] => p.rows.map((r) => r.cells.map((c) => c.text.replace(/\*\*/gu, "").trim()));
const bodyOf = (all: readonly (readonly string[])[], c: number): string[] => all.slice(1).map((r) => r[c] ?? "");
const isFigures = (cells: readonly string[]): boolean => cells.some((x) => /\d/u.test(x)) && cells.every((x) => x === "" || (FIGURE.test(x) && !DAY.test(x)));

/** Whether a table's words are looked up as figures: one of the columns after its names holds nothing else. */
export function holdsFigures(p: PieceNode): boolean {
  const all = cellsOf(p);
  return (all[0] ?? []).some((_, c) => c > 0 && isFigures(bodyOf(all, c)));
}

/** Whether a table holds nothing but figures after its names: a row says how much, not what happens. */
export function onlyFigures(p: PieceNode): boolean {
  const all = cellsOf(p);
  return (all[0]?.length ?? 0) > 1 && (all[0] ?? []).every((_, c) => c === 0 || isFigures(bodyOf(all, c)));
}

/** Whether the table's words stand in columns of these widths, in inches, a name on two lines at most and a figure on one. */
function holdsAt(all: readonly (readonly string[])[], widths: readonly number[], pt: number): boolean {
  return widths.every((w, c) => {
    const most = ((w - MARGINS) * 72) / (pt * LETTER);
    return all.every((r) => {
      const words = r[c] ?? "";
      const longest = Math.max(0, ...words.split(/\s+/u).map((x) => x.length));
      return longest <= most && words.length <= (c === 0 ? 2 : 1) * most;
    });
  });
}

/** How many times the least the largest may be for the least's bar to be seen. */
const FAR = 40;
/** A name that says its own unit, "Sickness days per head" or "Staff (FTE)". */
const OF_UNIT = /\([^)]*\)|(?<!\p{L})per(?!\p{L})/iu;
/** Whether bare numbers under these names are of one measure: whole or all with decimals, none against zero, none too small to see. */
export function isOneMeasure(names: readonly string[], values: readonly string[]): boolean {
  const all = values.map((v) => Number(v.replace(/,/gu, "")));
  const [least, most] = [Math.min(...all.filter((n) => n !== 0).map(Math.abs)), Math.max(...all.map(Math.abs))];
  return !names.some((n) => OF_UNIT.test(n)) && new Set(values.map((v) => v.includes("."))).size === 1 && (all.every((n) => n >= 0) || all.every((n) => n <= 0)) && most <= FAR * least;
}

/** The column a chart shows: of those that hold numbers of one unit, the one the title names, else the first. */
function columnOf(rows: readonly (readonly string[])[], head: readonly string[], title: string): { readonly c: number; readonly before: string; readonly after: string } | null {
  const found = head.flatMap((_, c) => {
    const cells = rows.map((r) => NUMBER.exec(r[c] ?? ""));
    const [first] = cells;
    if (c === 0 || first == null || rows.every((r) => YEAR.test(r[c] ?? ""))) return [];
    const [, before = "", , after = ""] = first;
    if (!cells.every((m) => m !== null && m[1] === before && m[3] === after)) return [];
    return before !== "" || after !== "" || isOneMeasure(rows.map((r) => r[0] ?? ""), cells.map((m) => m?.[2] ?? "")) ? [{ c, before, after }] : [];
  });
  const named = found.find(({ c }) => head[c] !== "" && title.toLowerCase().includes((head[c] ?? "").toLowerCase()));
  return named ?? found[0] ?? null;
}

const inch = (n: number): string => n.toFixed(2);
const BOX = /· x [\d.]+ y [\d.]+ w [\d.]+ h [\d.]+/u;

/** The form of a table with figures, over its own line alone; null where it has none better than it is. */
export function tableForm(p: PieceNode, at: TableAt): (Form & { readonly over: "its line" | "all" }) | null {
  const all = cellsOf(p);
  const [head = [], ...body] = all;
  if (head.length === 2 && body.length <= CARDS && body.length > 1 && body.every((r) => /\d/u.test(r[1] ?? "")) && columnOf(body, head, "") === null)
    return {
      what: "cards that show each figure large",
      over: "all",
      lines: [`pieces · ${body.length === 4 ? "grid 2" : "row"}`, ...body.flatMap(([name = "", figure = ""]) => [`  - stat: ${figure}`, `    heading: ${name}`])],
    };
  const { box } = p;
  if (box === null || !BOX.test(at.line)) return null;
  const high = Math.min(at.foot - box.y, ROW * all.length);
  if (high < box.h) return null;
  const boxed = (w: number): string => at.line.replace(BOX, `· x ${inch(box.x)} y ${inch(box.y)} w ${inch(w)} h ${inch(high)}`);
  const pt = Number(/ · text (\d+(?:\.\d+)?) pt/u.exec(at.line)?.[1] ?? 20);
  const own = / · widths ([\d., ]+) in/u.exec(at.line)?.[1]?.split(",").map(Number) ?? head.map(() => box.w / head.length);
  const parts = isTotalled(all, true) ? body.slice(0, -1) : body;
  const shown = columnOf(parts, head, at.title);
  const kept = Math.round(box.w * KEPT * 100) / 100;
  const names = parts.map((r) => r[0] ?? "");
  if (shown !== null && parts.length > 1 && box.w >= WIDE && names.every((n) => n !== "" && n.length <= NAME) && holdsAt(all, own.map((w) => w * KEPT), pt)) {
    const { c, before, after } = shown;
    const x = box.x + kept + APART;
    return {
      what: `a chart of its ${head[c] ?? "figures"} beside it, as high as the table`,
      over: "its line",
      lines: [
        `chart ${names.every((n) => PERIOD.test(n) && n.length <= 8) ? "column" : "bar"} · x ${inch(x)} y ${inch(box.y)} w ${inch(box.x + box.w - x)} h ${inch(high)}`,
        `  title: ${head[c] ?? ""}`,
        `  categories: ${names.join(" · ")}`,
        `  series "${head[c] ?? ""}": ${parts.map((r) => (NUMBER.exec(r[c] ?? "")?.[2] ?? "").replace(/,/gu, "")).join(" · ")}`,
        `  number format: ${after === "" ? `${before}#,##0${parts.some((r) => (r[c] ?? "").includes(".")) ? ".0#" : ""}` : '0"%"'}`,
        boxed(kept),
      ],
    };
  }
  return high - box.h < TALLER ? null : { what: "taller rows", over: "its line", lines: [boxed(box.w)] };
}
