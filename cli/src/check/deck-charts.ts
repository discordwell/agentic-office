// The charts of a deck as a person sees them: one that draws nothing, as no value is stored in it, unless its figures are
// gone from its data sheet too and words over it, or there in place of each, say why; one whose figures are others than
// those of its own data sheet, which PowerPoint draws as soon as somebody opens it; one whose legend lies over the plot;
// values that print over each other on its bars; an axis title too large, as no size was given it; and names along an axis
// printed on bars that go below zero. Of a deck as it was, only what the change brought.
import { cut, pieceWords, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import { cellPoint, chartSource, EMU_PT, openEmbedded, readChart, refCells, unsaidIn, type ChartRead } from "@agentic-office/service/core/charts";
import { intersect } from "@agentic-office/service/core/fit";
import { partXml } from "@agentic-office/service/core/opc";
import type { PieceModel } from "@agentic-office/service/core/pml";
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import type { XmlTokens } from "@agentic-office/service/core/xml";
import type { PartName } from "@agentic-office/types";
import { namesUnderBars } from "./chart-axis-names.ts";
import { titlesTooLarge } from "./chart-axis-titles.ts";
import { cutOff } from "./chart-ends.ts";
import { brought, type ChartFault } from "./chart-faults.ts";
import { labelsOver } from "./chart-labels.ts";
import { unlikeCells } from "./chart-stored.ts";
import { labelsUnsaid, legendOver } from "./chart-unsaid.ts";
import type { DeckLook } from "./parts.ts";

type Said = Pick<ChartFault, "what" | "seen" | "fix" | "rank"> & { readonly reach?: number };

const every = (ps: readonly PieceModel[]): PieceModel[] => ps.flatMap((p) => [p, ...every(p.children)]);
const BOTH = "Write the same figures in the chart and in its data sheet (python-pptx: `chart.replace_data`)";

/** The workbook a chart has its figures from, held in the deck; null for none. */
function sheetOf({ doc }: DeckRead, part: PartName, read: ChartRead): WorkbookModel | null {
  const source = chartSource(doc, part, read);
  const book = source.kind === "embedded" ? openEmbedded(doc, source.part) : null;
  return book === null || typeof book === "string" ? null : book.model;
}

/** What the cells hold that its values come from; null where a series has none. */
function heldFor(read: ChartRead, book: WorkbookModel): (string | number | null)[] | null {
  const of = read.series.map(({ values }) => {
    const from = values.ref === null ? null : refCells(book, values.ref);
    return from === null ? null : from.cells.map(({ row, col }) => cellPoint(from.sheet.cells.get(row, col)));
  });
  return of.includes(null) ? null : of.flatMap((cells) => cells ?? []);
}
/** Whether each of these cells says the same in words, as "withheld", where a figure was. */
const saysWhy = (cells: readonly unknown[]): boolean => {
  const [first] = cells;
  return cells.length > 1 && typeof first === "string" && /^\P{N}*\p{L}{3}/u.test(first) && cells.every((c) => c === first);
};

/** No series has a value to draw. */
const isEmpty = (read: ChartRead): boolean => !read.series.some((s) => s.values.points.some((v) => typeof v === "number"));
/** What an empty chart is told of; null where words stand over it (`told`), or in its data sheet for each figure, which say why it is empty. */
function nothing(read: ChartRead, book: WorkbookModel | null, told: boolean): Said | null {
  const held = book === null ? null : heldFor(read, book);
  if (held === null || held.some((v) => typeof v === "number")) return { what: "draws nothing", seen: "it draws nothing: no value is stored in it", fix: BOTH, rank: 1 };
  const fix = "Write its figures into both (python-pptx: `chart.replace_data`), or take the chart out if they were meant to go";
  return told || saysWhy(held) ? null : { what: "draws nothing", seen: "it draws nothing: neither it nor its data sheet holds a figure", fix, rank: 1 };
}

/** The share of a chart that words set over it take. */
const OVER = 0.25;
/** Whether other pieces with words lie over a good part of a chart, as a mark on figures that are withheld does. */
function wordsOver(p: PieceModel, pieces: readonly PieceModel[]): boolean {
  const over = pieces.slice(pieces.indexOf(p) + 1).filter((o) => pieceWords(o) !== "").map((o) => intersect(o.box, p.box));
  return over.reduce((sum, b) => sum + (b === null ? 0 : b.w * b.h), 0) >= OVER * p.box.w * p.box.h;
}

/** Figures and words drawn that its own data sheet has not. */
function unlikeSheet(book: WorkbookModel | null, t: XmlTokens, read: ChartRead): Said | null {
  const all = book === null ? [] : unlikeCells(t, read, book);
  const [first] = all;
  if (first === undefined) return null;
  const more = all.length === 1 ? "" : `, and ${all.length - 1} more unlike it`;
  const fix = all.every((u) => u.what === "name") ? `Write ${all.length === 1 ? `it into ${first.at} of the data sheet` : "the names into the data sheet"} too, as the chart has ${all.length === 1 ? "it" : "them"} (or both in one: python-pptx \`chart.replace_data\`)` : BOTH;
  return { what: "unlike its sheet", seen: `it draws ${first.shown} where its own data sheet holds ${first.holds} (${first.at})${more}, and changes as soon as somebody opens its data`, fix, rank: 2, reach: all.length };
}

function faultsOf(deck: DeckRead, p: PieceModel, slide: string, alone: boolean, told: boolean): ChartFault[] {
  return (p.kept?.parts ?? []).flatMap((part): ChartFault[] => {
    const x = partXml(deck.doc, part);
    const read = x?.ok === true ? readChart(x.xml.tokens) : null;
    if (x?.ok !== true || read === null || read.ex || read.plots.length === 0) return [];
    const t = x.xml.tokens;
    const frame = { w: p.box.w / EMU_PT, h: p.box.h / EMU_PT };
    const book = sheetOf(deck, part, read);
    const unsaid = unsaidIn(t, read);
    const drawn = [
      unlikeSheet(book, t, read),
      legendOver(unsaid, "python-pptx: `legend.include_in_layout = False`"),
      labelsUnsaid(unsaid, deck.doc),
      labelsOver(t, read, frame),
      titlesTooLarge(t, read, frame),
      namesUnderBars(t, read, "python-pptx: `chart.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW`"),
      ...cutOff(t, read),
    ];
    const said = isEmpty(read) ? [nothing(read, book, told)] : drawn;
    const title = read.title?.text.trim() ?? "";
    const at = `${slide}, the chart${title !== "" ? ` "${cut(title)}"` : alone ? "" : ` "${cut(p.name)}"`}`;
    const signs = [`${title} ${read.series.map((s) => s.name?.text ?? "").join(" ")}`, part];
    return said.flatMap((s) => (s === null ? [] : [{ reach: 1, ...s, at, signs }]));
  });
}

const faultsIn = (deck: DeckRead): ChartFault[] =>
  deck.deck.slides.flatMap((s, i) => {
    const pieces = every(s.pieces);
    const charts = pieces.filter((p) => p.kind === "chart");
    return charts.flatMap((p) => faultsOf(deck, p, `slide ${i + 1}`, charts.length === 1, wordsOver(p, pieces)));
  });

/** What is wrong with the charts of a deck, less what stood in it as it was; `was`: null where that is not known. */
export const deckCharts = ({ was, now }: Pick<DeckLook, "was" | "now">): Finding[] => brought(was === null ? [] : faultsIn(was), faultsIn(now));
