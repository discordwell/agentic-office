// A deck write tool's parsed wire input as one DeckBatch at the base it names: the core's terms, anchors checked for
// their grammar, lengths in EMU. doc.revert is a call with its ops and no batch ops.
import type {
  DeckBulletsInput,
  DeckDeleteInput,
  DeckChartInput,
  DeckEditInput,
  DeckFormatInput,
  DeckInsertInput,
  DeckNote,
  DeckPictureInput,
  DeckPlaceInput,
  DeckSlidesInput,
  DeckStyleInput,
  DeckShapesInput,
  DeckTableInput,
  Parsed,
  RevertInput,
  SessionAttachments,
} from "@agentic-office/contracts";
import type { DeckOp, DraftRev, OpId } from "@agentic-office/types";
import { chartOps } from "./parse-chart.ts";
import { bulletsOps, pictureOps, placeOps } from "./parse-deck.ts";
import { Refusal, type ParseKit } from "./parse-kit.ts";
import { slideOps, styleOps } from "./parse-slides.ts";
import { shapeOps } from "./parse-shapes.ts";
import { tableOps } from "./parse-table.ts";
import { deleteOps, editOps, formatOps, insertOps } from "./parse-text.ts";
import type { DeckCall, DeckTool, DeckView } from "./types.ts";

type Input = Readonly<Record<string, unknown>>;

const PARSERS: Readonly<
  Record<Exclude<DeckTool, "doc.revert">, (k: ParseKit, i: Input) => DeckOp[]>
> = {
  "doc.edit": (k, i) => editOps(k, i as unknown as DeckEditInput),
  "doc.insert": (k, i) => insertOps(k, i as unknown as DeckInsertInput),
  "doc.delete": (k, i) => deleteOps(k, i as unknown as DeckDeleteInput),
  "doc.format": (k, i) => formatOps(k, i as unknown as DeckFormatInput),
  "deck.bullets": (k, i) => bulletsOps(k, i as unknown as DeckBulletsInput),
  "deck.place": (k, i) => placeOps(k, i as unknown as DeckPlaceInput),
  "deck.slides": (k, i) => slideOps(k, i as unknown as DeckSlidesInput),
  "deck.table": (k, i) => tableOps(k, i as unknown as DeckTableInput),
  "deck.shapes": (k, i) => shapeOps(k, i as unknown as DeckShapesInput),
  "deck.picture": (k, i) => pictureOps(k, i as unknown as DeckPictureInput),
  "deck.style": (k, i) => styleOps(k, i as unknown as DeckStyleInput),
  "deck.chart": (k, i) => chartOps(k, i as unknown as DeckChartInput),
};

export const isDeckTool = (tool: string): tool is DeckTool =>
  tool === "doc.revert" || tool in PARSERS;

export function parseDeckCall(
  tool: string,
  input: Input,
  view: DeckView,
  attachments: SessionAttachments,
): Parsed<DeckCall, "pptx"> {
  if (!isDeckTool(tool)) throw new TypeError(`${tool} is not a deck write tool`);
  const base = (typeof input["base"] === "number" ? input["base"] : 0) as DraftRev;
  const note = typeof input["note"] === "string" ? { note: input["note"] } : {};
  if (tool === "doc.revert") {
    const ops = (input as unknown as RevertInput).ops.map((n) => n as OpId);
    return { ok: true, batch: { tool, batch: { base, ops: [] }, revert: ops, input }, notes: [] };
  }
  const notes: DeckNote[] = [];
  try {
    const ops = PARSERS[tool]({ state: view.state, notes, attachments }, input);
    return { ok: true, batch: { tool, batch: { base, ops, ...note }, revert: null, input }, notes };
  } catch (e) {
    if (e instanceof Refusal) return { ok: false, reason: e.reason };
    throw e;
  }
}
