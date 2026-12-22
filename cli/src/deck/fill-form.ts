// What fills a slide whose content ends half way down: the form its own words ask for, as the lines to write in their
// place. Dates are a timeline, two to six short points cards, one figure a card that shows it large. A slide that
// already shows more than one list or one table has none: what fills it is not in its words.
import type { PieceNode } from "@agentic-office/service/ao/deck";
import { figureIn } from "./one-figure.ts";

/** One point of a slide: a line of its list with the deeper ones under it, or a row of its table. */
interface Point {
  readonly words: string;
  readonly under: readonly string[];
  readonly numbered: boolean;
}

/** A form: what a person sees, the line it opens with, and what goes under that. */
interface Form {
  readonly what: string;
  readonly opens: string;
  readonly item: string;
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

/** A point of no more characters is a card's heading as it is; one of more than MOST is a paragraph, no card's. */
const SHORT = 45;
const MOST = 150;
/** The most lines of text a card's example shows. */
const MOST_TEXT = 3;
/** The most cards a row holds, and the most a slide shows. */
const ROW = 3;
const CARDS = 6;

/** Places that say what the slide is about or is part of, not its content. */
const FRAME = /^(?:title|subtitle|kicker|takeaway|slide number|footer|date)\b/u;

function pointsOf(p: PieceNode): Point[] {
  if (p.rows.length > 0)
    return p.rows.slice(1).map((r) => ({
      words: r.cells[0]?.text.trim() ?? "",
      under: r.cells.slice(1).flatMap((c) => (c.text.trim() === "" ? [] : [c.text.trim()])),
      numbered: false,
    }));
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
const line = (key: string, words: string, first = false): string => `\`${first ? "- " : ""}${key}: ${words}\``;
/** A plain number, as a chart takes it: 1,310 or 4.5; none with a unit or a currency, which it would lose. */
const NUMBER = /^-?\d[\d,]*(?:\.\d+)?$/u;

/** A table of plain numbers as a chart's lines: its first column the categories, its second the series. */
function chartOf(p: PieceNode): Form | null {
  const [head, ...rows] = p.rows.map((r) => r.cells.map((c) => plain(c.text.trim())));
  const others = rows.flatMap((r) => r.slice(1));
  if (head === undefined || rows.length < 2 || others.length === 0 || !others.every((v) => NUMBER.test(v))) return null;
  const categories = rows.map((r) => r[0] ?? "").join(" · ");
  const values = rows.map((r) => (r[1] ?? "").replace(/,/gu, "")).join(" · ");
  const series = `\`series "${head[1] ?? ""}": ${values}\``;
  const each = (head.length > 2 ? "a series a column, the first " : "") + series;
  return { what: "a chart of its numbers", opens: "chart column", item: `\`categories: ${categories}\`, ${each}` };
}

const listed = (xs: readonly string[]): string => xs.join(", ");

/** A step's two lines, from its first words; null where they are no date. */
function step(p: Point): string | null {
  const m = DATED.exec(plain(p.words));
  if (m === null) return null;
  const rest = [m[2] ?? "", ...p.under].find((x) => x !== "") ?? "what happens then";
  return listed([line("heading", m[1] ?? "", true), line("text", rest)]);
}

/** A card's lines, from its point's words. */
function card(p: Point): string {
  const words = plain(p.words);
  const named = NAMED.exec(words);
  const [heading, text] =
    named !== null
      ? [named[1] ?? "", [named[2] ?? "", ...p.under]]
      : words.length <= SHORT
        ? [words, p.under]
        : ["its point in two to five words", ["the rest of its words"]];
  const lines = [line("heading", heading, !p.numbered), ...text.slice(0, MOST_TEXT).map((t) => line("text", t))];
  return listed(p.numbered ? [line("number", "1", true), ...lines] : lines);
}

const how = (n: number): string => (n <= ROW ? "row" : n === 4 ? "grid 2" : "grid 3");

/** These points' form; null where none fits them. */
function formOf(points: readonly Point[]): Form | null {
  const [first] = points;
  if (first === undefined || points.some((p) => p.words === "" || p.words.length > MOST)) return null;
  if (points.length === 1) {
    const found = figureIn(plain(first.words));
    if (found === null || first.under.length > 0) return null;
    const item = listed([line("stat", found.figure, true), line("text", found.rest), line("tone", "dark")]);
    return { what: "its figure drawn large", opens: "pieces · row", item: `one item: ${item}` };
  }
  if (points.length > CARDS) return null;
  const each = (item: string): string => `an item for each of the ${points.length}, the first ${item}`;
  const steps = points.map(step);
  if (steps.every((s) => s !== null))
    return { what: "a timeline", opens: "pieces · timeline", item: each(steps[0] ?? "") };
  return { what: "cards", opens: `pieces · ${how(points.length)}`, item: each(card(first)) };
}

/** What fills the slide, as a receipt says it after the empty part; null where its words name no form. */
export function fillForm(pieces: readonly PieceNode[]): string | null {
  const shown = pieces.filter((p) => !FRAME.test(p.label));
  const [own] = shown;
  if (own === undefined || shown.length > 1 || own.anchor === null || own.members.length > 0) return null;
  const form = chartOf(own) ?? formOf(pointsOf(own));
  if (form === null) return null;
  return `Filled by ${form.what}: in place of {${own.anchor}} and the lines under it write \`${form.opens}\` and under it ${form.item}`;
}
