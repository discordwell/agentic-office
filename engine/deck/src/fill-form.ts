// What fills a slide whose content ends half way down: the form its own words ask for, as the lines to write in their
// place. Dates are a timeline, two to six short points cards, one figure a card that shows it large; a table of figures
// stays a table (table-form.ts). A slide that already shows more than one list or one table has none: what fills it is
// not in its words.
import { isTotalled, type PieceNode } from "@agentic-office/service/ao/deck";
import { figureIn } from "./one-figure.ts";
import { holdsFigures, isOneMeasure, NUMBER, onlyFigures, tableForm, type TableAt } from "./table-form.ts";

/** One point of a slide: a line of its list with the deeper ones under it, or a row of its table. */
interface Point {
  readonly words: string;
  readonly under: readonly string[];
  readonly numbered: boolean;
}

/** A form: what a person sees, and the lines that write it, from the slide's own words. */
export interface Form {
  readonly what: string;
  readonly lines: readonly string[];
  /** The lines go over the piece's own line alone, and what stands under it stays; absent: over all its lines. */
  readonly over?: "its line" | "all";
}

const MONTH =
  "(?:January|February|March|April|May|June|July|August|September|October|November|December|Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sept?|Oct|Nov|Dec)\\.?";
/** A date or a part of a year at a line's start, and the mark that parts it from what happens then. */
const DATED = new RegExp(
  `^((?:(?:by|from|on|in|until|end of|early|mid|late)[ -])?(?:\\d{1,2}(?:st|nd|rd|th)? ${MONTH}(?:,? \\d{4})?|${MONTH}(?: \\d{1,2}(?:st|nd|rd|th)?)?(?:,? \\d{4})?|\\d{4}-\\d{2}-\\d{2}|\\d{1,2}/\\d{1,2}/\\d{2,4}|Q[1-4](?: \\d{4})?|(?:week|month|day) \\d+|(?:19|20)\\d{2}))(?![\\p{L}\\p{N}])\\s*[:,–—-]?\\s*(.*)$`,
  "iu",
);
/** A point's name and what is said of it: "Loud: the top deck hums". */
const NAMED = /^(.{2,40}?)(?::| [–—-])\s+(\S.*)$/u;

/** A point of more characters is a paragraph, no card's. */
const MOST = 150;
/** The most cards a row holds, and the most a slide shows. */
const ROW = 3;
const CARDS = 6;
/** The most characters of a heading on a card a half of the slide wide, and on one a third of it wide. */
const HEADING = { half: 110, third: 70 } as const;
/** The most rows and columns of a table whose rows read as cards as well as in it. */
const ROWS = 4;
const COLUMNS = 5;
/** The most characters a chart's axis takes for one name, and more names than this read better down its side. */
const NAME = 36;
const ACROSS = 14;

/** Places that say what the slide is about or is part of, not its content. */
const FRAME = /^(?:title|subtitle|kicker|takeaway|slide number|footer|date)\b/u;

function pointsOf(p: PieceNode): Point[] {
  if (p.rows.length > 0) {
    // With two columns or more after the name, a value says little without its column's.
    const heads = (p.rows[0]?.cells ?? []).map((c) => (p.rows[0]?.cells.length === 2 ? "" : `${c.text.trim()}: `));
    return p.rows.slice(1).map((r) => ({
      words: r.cells[0]?.text.trim() ?? "",
      under: r.cells.flatMap((c, k) => (k === 0 || c.text.trim() === "" ? [] : [`${heads[k] ?? ""}${c.text.trim()}`])),
      numbered: false,
    }));
  }
  if (p.text !== null) return [{ words: p.text.trim(), under: [], numbered: false }];
  const lines = p.paras.filter((q) => q.text.trim() !== "");
  const top = Math.min(...lines.map((q) => q.level));
  const out: { words: string; under: string[]; numbered: boolean }[] = [];
  for (const q of lines) {
    const last = out.at(-1);
    if (q.level > top && last !== undefined) last.under.push(q.text.trim());
    else out.push({ words: q.text.trim(), under: [], numbered: q.number !== null });
  }
  return out;
}

const plain = (words: string): string => words.replace(/\*\*/gu, "").replace(/[.:]$/u, "");
const capital = (words: string): string => words.replace(/^\p{Ll}/u, (c) => c.toUpperCase());

/** An item's lines: its first after a dash, the rest in line with it. */
const item = (...lines: readonly (readonly [key: string, words: string])[]): string[] =>
  lines.map(([k, w], i) => `${i === 0 ? "  - " : "    "}${k}: ${w}`);

/** The fewest categories of a chart, and the fewest that are left of a table with a total. */
const [FEWEST, PARTS] = [2, 3];

/**
 * A table of numbers of one unit as a chart: its first column the categories, each other column a series. The row that
 * totals the others is no category: its bar would dwarf its own parts.
 */
function chartOf(p: PieceNode): Form | null {
  const all = p.rows.map((r) => r.cells.map((c) => plain(c.text.trim())));
  const totalled = isTotalled(all, true);
  const [head, ...rows] = totalled ? all.slice(0, -1) : all;
  if (head === undefined || rows.length < (totalled ? PARTS : FEWEST) || head.length < 2 || head.length > 4) return null;
  const cells = rows.map((r) => r.slice(1).map((v) => NUMBER.exec(v)));
  const [first] = cells[0] ?? [];
  if (first == null) return null;
  const [, before = "", , after = ""] = first;
  if (!cells.every((r) => r.every((m) => m !== null && m[1] === before && m[3] === after))) return null;
  if (before === "" && after === "" && !isOneMeasure(rows.map((r) => r[0] ?? ""), cells.flatMap((r) => r.map((m) => m?.[2] ?? "")))) return null;
  const names = rows.map((r) => (r[0] ?? "").split(/: | \(/u)[0] ?? "");
  if (names.some((n) => n === "" || n.length > NAME)) return null;
  const series = head
    .slice(1)
    .map((h, c) => `  series "${h}": ${cells.map((r) => (r[c]?.[2] ?? "").replace(/,/gu, "")).join(" · ")}`);
  const format = before !== "" ? [`  number format: ${before}#,##0`] : after !== "" ? ['  number format: 0"%"'] : [];
  const kind = names.some((n) => n.length > ACROSS) ? "chart bar" : "chart column";
  return { what: totalled ? "a chart of its numbers, their total left to the title" : "a chart of its numbers", lines: [kind, `  categories: ${names.join(" · ")}`, ...series, ...format] };
}

/** A step's lines, from its first words; null where they are no date. */
function step(p: Point): string[] | null {
  const m = DATED.exec(plain(p.words));
  if (m === null) return null;
  const rest = [m[2] ?? "", ...p.under].filter((x) => x !== "").map(plain);
  return rest.length === 0 ? null : item(["heading", capital(m[1] ?? "")], ["text", capital(rest.join("; "))]);
}

/** A card's lines, from its point's words: a heading where `headed` or the point names itself, else its text alone. */
function card(p: Point, i: number, headed: boolean): string[] {
  const words = plain(p.words);
  const named = NAMED.exec(words);
  const [heading, text] =
    named !== null
      ? [named[1] ?? "", [capital(named[2] ?? ""), ...p.under]]
      : headed || p.under.length > 0
        ? [words, p.under]
        : ["", [words]];
  return item(
    ...(p.numbered ? [["number", String(i + 1)] as const] : []),
    ...(heading === "" ? [] : [["heading", heading] as const]),
    ...text.map((t) => ["text", plain(t)] as const),
  );
}

const TIMELINE = "pieces · timeline";
const how = (n: number): string => (n <= ROW ? "row" : n === 4 ? "grid 2" : "grid 3");

/** These points' form; null where none fits them. */
function formOf(points: readonly Point[]): Form | null {
  const [first] = points;
  if (first === undefined || points.some((p) => p.words === "" || p.words.length > MOST)) return null;
  if (points.length === 1) {
    const found = figureIn(plain(first.words));
    if (found === null || first.under.length > 0) return null;
    const lines = item(["stat", found.figure], ["text", found.rest], ["tone", "dark"]);
    return { what: "its figure drawn large", lines: ["pieces · row", ...lines] };
  }
  if (points.length > CARDS) return null;
  const steps = points.map(step);
  if (steps.every((s) => s !== null))
    return { what: "a timeline", lines: [TIMELINE, ...steps.flat()] };
  const most = points.length === 2 || points.length === 4 ? HEADING.half : HEADING.third;
  const headed = points.every((p) => NAMED.test(plain(p.words)) || plain(p.words).length <= most);
  return {
    what: "cards, each better with an `icon:` that suits it",
    lines: [`pieces · ${how(points.length)}`, ...points.flatMap((p, i) => card(p, i, headed))],
  };
}

/** The one piece that is a slide's content; null where it has none or more, or a group. */
export function contentOf(pieces: readonly PieceNode[]): PieceNode | null {
  const shown = pieces.filter((p) => !FRAME.test(p.label));
  const [own] = shown;
  return own === undefined || shown.length > 1 || own.anchor === null || own.members.length > 0 ? null : own;
}

/** The form that shows the piece's words; null where they name none. `at`: where the piece stands, for a table. */
export function formFor(own: PieceNode, at: TableAt): Form | null {
  const chart = chartOf(own);
  if (chart !== null) return chart;
  const form = formOf(pointsOf(own));
  if (onlyFigures(own) || (form?.lines[0] !== TIMELINE && holdsFigures(own))) return tableForm(own, at);
  const wide = own.rows.length > ROWS + 1 || (own.rows[0]?.cells.length ?? 0) > COLUMNS;
  return wide && form?.lines[0] !== TIMELINE ? null : form;
}

/** Two short lists side by side as a column of cards each; null for any other two. */
export function sidesForm(left: PieceNode, right: PieceNode): Form | null {
  const forms = [left, right].map((p) => (p.paras.length < 2 || p.paras.length > ROWS ? null : formOf(pointsOf(p))));
  const [a, b] = forms.map((f) => (f === null || f.lines[0] === TIMELINE ? null : f.lines.slice(1)));
  if (a == null || b == null) return null;
  return { what: "a column of cards each", lines: ["pieces · column", ...a, "pieces · column · beside", ...b] };
}

/** The lines to write over a piece's own, from its first to its last or over its first alone, as a receipt says them. */
export function writeOver({ line: from, last }: Pick<PieceNode, "line" | "last">, form: Form): string {
  const to = form.over === "its line" ? from : last;
  return [
    `write these lines over ${to > from ? `lines ${from} to ${to}` : `line ${from}`}:`,
    ...form.lines.map((l) => `    ${l}`),
  ].join("\n");
}
