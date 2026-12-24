// The charts of a deck as a person sees them: one that draws nothing, as no value is stored in it; one whose figures are
// others than those of its own data sheet, which PowerPoint draws as soon as somebody opens it; one whose legend lies over
// the plot; values that print over each other on its bars; an axis title too large, as no size was given it; and names along
// an axis printed on bars that go below zero. Of a deck as it was, only what the change brought.
import { cut, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import { chartSource, EMU_PT, openEmbedded, readChart, unsaidIn, type ChartRead } from "@agentic-office/service/core/charts";
import { partXml } from "@agentic-office/service/core/opc";
import type { PieceModel } from "@agentic-office/service/core/pml";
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

/** No series has a value to draw. */
const nothing = (read: ChartRead): Said | null =>
  read.series.some((s) => s.values.points.some((v) => typeof v === "number"))
    ? null
    : { what: "draws nothing", seen: "it draws nothing: no value is stored in it", fix: BOTH, rank: 1 };

/** Figures and words drawn that its own data sheet has not. */
function unlikeSheet({ doc }: DeckRead, part: PartName, t: XmlTokens, read: ChartRead): Said | null {
  const source = chartSource(doc, part, read);
  const book = source.kind === "embedded" ? openEmbedded(doc, source.part) : null;
  const all = book === null || typeof book === "string" ? [] : unlikeCells(t, read, book.model);
  const [first] = all;
  if (first === undefined) return null;
  const more = all.length === 1 ? "" : `, and ${all.length - 1} more unlike it`;
  return { what: "unlike its sheet", seen: `it draws ${first.shown} where its own data sheet holds ${first.holds} (${first.at})${more}, and changes as soon as somebody opens its data`, fix: BOTH, rank: 2, reach: all.length };
}

function faultsOf(deck: DeckRead, p: PieceModel, slide: string, alone: boolean): ChartFault[] {
  return (p.kept?.parts ?? []).flatMap((part): ChartFault[] => {
    const x = partXml(deck.doc, part);
    const read = x?.ok === true ? readChart(x.xml.tokens) : null;
    if (x?.ok !== true || read === null || read.ex || read.plots.length === 0) return [];
    const t = x.xml.tokens;
    const frame = { w: p.box.w / EMU_PT, h: p.box.h / EMU_PT };
    const none = nothing(read);
    const unsaid = unsaidIn(t, read);
    const drawn = [
      unlikeSheet(deck, part, t, read),
      legendOver(unsaid, "python-pptx: `legend.include_in_layout = False`"),
      labelsUnsaid(unsaid, deck.doc),
      labelsOver(t, read, frame),
      titlesTooLarge(t, read, frame),
      namesUnderBars(t, read, "python-pptx: `chart.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW`"),
      ...cutOff(t, read),
    ];
    const said = none !== null ? [none] : drawn;
    const title = read.title?.text.trim() ?? "";
    const at = `${slide}, the chart${title !== "" ? ` "${cut(title)}"` : alone ? "" : ` "${cut(p.name)}"`}`;
    const signs = [`${title} ${read.series.map((s) => s.name?.text ?? "").join(" ")}`, part];
    return said.flatMap((s) => (s === null ? [] : [{ reach: 1, ...s, at, signs }]));
  });
}

const faultsIn = (deck: DeckRead): ChartFault[] =>
  deck.deck.slides.flatMap((s, i) => {
    const charts = every(s.pieces).filter((p) => p.kind === "chart");
    return charts.flatMap((p) => faultsOf(deck, p, `slide ${i + 1}`, charts.length === 1));
  });

/** What is wrong with the charts of a deck, less what stood in it as it was; `was`: null where that is not known. */
export const deckCharts = ({ was, now }: Pick<DeckLook, "was" | "now">): Finding[] => brought(was === null ? [] : faultsIn(was), faultsIn(now));
