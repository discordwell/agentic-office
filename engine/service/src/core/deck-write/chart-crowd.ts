// Value labels a chart of the deck is given that print over each other in its box, as large as its bars leave room for
// (charts/label-room.ts): said beside the facts, with the box that gives them room, for the save to tell.
import type { AnchorId, Box, DeckChartOp, PartName } from "@agentic-office/types";
import { EMU_PT, labelRoom, labelsFitted, readChart, type Frame } from "../charts/index.ts";
import { tokenizeXml } from "../xml/tokenize.ts";
import type { DeckWork } from "./work.ts";

export const inPoints = (b: Pick<Box, "w" | "h">): Frame => ({ w: b.w / EMU_PT, h: b.h / EMU_PT });

/** What the line of a chart whose labels are crowded starts with. */
export const crowdedChart = (anchor: string): string => `chart {${anchor}} labels crowded: `;

export function sayCrowded(w: DeckWork, anchor: AnchorId, xml: string, box: Pick<Box, "w" | "h">): void {
  const r = tokenizeXml(xml);
  const needs = r.ok ? labelRoom(r.tokens, readChart(r.tokens), inPoints(box))?.needs : undefined;
  if (needs === undefined) return;
  const inches = (pt: number): string => (Math.ceil((pt / 72) * 10) / 10).toFixed(2);
  const said = `${crowdedChart(anchor)}${needs === null ? "none" : `w ${inches(needs.w)} h ${inches(needs.h)}`}`;
  if (!w.facts.said.includes(said)) w.facts.said.push(said);
}

/** Labels a chart that stands is given, drawn as large as its bars leave room for, or at the size the op names. */
export function fitLabels(w: DeckWork, op: Extract<DeckChartOp, { op: "chart_look" }>, part: PartName, box: Pick<Box, "w" | "h">): void {
  const sized = op.sizes.some((s) => s.part === "data labels" || s.part === "all");
  w.plan.reshape(part, (xml) => {
    const out = sized ? xml : labelsFitted(xml, inPoints(box));
    sayCrowded(w, op.anchor, out, box);
    return out;
  });
}
