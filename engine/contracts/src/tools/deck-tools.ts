// The deck tools as the engine's table holds them, loaded up front in a session that holds a deck, and the deck
// forms of the shared tools: the five text tools, doc.revert, doc.check and doc.finish, for each set of formats a
// session may hold.
import { z } from "zod";
import type { Schema, ToolManifest } from "@agentic-office/tools";
import type { DraftRev } from "@agentic-office/types";
import { DeckIconsOutputSchema } from "../deck/icons.ts";
import { DeckProjectionSchema } from "../deck/projection.ts";
import { DeckSearchOutputSchema } from "../deck/search.ts";
import { DeckWriteResultSchema } from "../deck/receipt.ts";
import { DeckCheckReportSchema } from "../deck/report.ts";
import { RefusedSchema, WriteResultSchema } from "../receipt.ts";
import { DraftRevSchema } from "../schemas.ts";
import { docCheck } from "./check.ts";
import { docDelete } from "./delete.ts";
import { docEdit } from "./edit.ts";
import { docFinish } from "./finish.ts";
import { docFormat } from "./format.ts";
import { docInsert } from "./insert.ts";
import { docRevert } from "./revert.ts";
import { docSearch } from "./search.ts";
import {
  DeckBulletsInputSchema,
  DeckPlaceInputSchema,
  DeckReadInputSchema,
  DeckRenderInputSchema,
  DeckSlidesInputSchema,
  DeckStyleInputSchema,
} from "./deck-inputs.ts";
import { DeckChartInputSchema } from "./deck-chart-inputs.ts";
import { DeckPictureInputSchema } from "./deck-picture-inputs.ts";
import { DeckShapesInputSchema } from "./deck-shape-inputs.ts";
import { DeckTableInputSchema } from "./deck-table-inputs.ts";
import {
  DeckDeleteInputSchema,
  DeckEditInputSchema,
  DeckFormatInputSchema,
  DeckInsertInputSchema,
  DeckSearchInputSchema,
  MixedFormatInputSchema,
  MixedInsertInputSchema,
} from "./deck-shared-inputs.ts";
import { engineTool } from "./common.ts";

/** What deck.render returns: one PNG per slide asked, or why none was drawn. */
export interface DeckRenderOutput {
  readonly doc: string;
  readonly draft: DraftRev;
  readonly images: readonly { readonly slide: number; readonly png: Uint8Array }[];
  readonly substituted: readonly {
    readonly font: string;
    readonly drawnWith: string;
    readonly widthsEqual: boolean;
  }[];
  readonly failed: {
    readonly why: "deadline" | "load_failed" | "renderer_fault";
    readonly detail: string;
  } | null;
}
export const DeckRenderOutputSchema: Schema<DeckRenderOutput> = z.strictObject({
  doc: z.string(),
  draft: DraftRevSchema,
  images: z.array(
    z.strictObject({ slide: z.number().int().min(1), png: z.instanceof(Uint8Array) }),
  ),
  substituted: z.array(
    z.strictObject({ font: z.string(), drawnWith: z.string(), widthsEqual: z.boolean() }),
  ),
  failed: z.nullable(
    z.strictObject({
      why: z.enum(["deadline", "load_failed", "renderer_fault"]),
      detail: z.string(),
    }),
  ),
});

type DeckToolName = `deck.${string}`;

const deckTool = <I, O>(
  name: DeckToolName,
  input: Schema<I>,
  output: Schema<O>,
  risk: "read" | "write",
): ToolManifest<I, O> =>
  engineTool<I, O>({ name, input, output, risk, returnsFacts: risk === "read" });

const write = DeckWriteResultSchema;
export const deckRead: ToolManifest = deckTool(
  "deck.read",
  DeckReadInputSchema,
  z.union([DeckProjectionSchema, DeckIconsOutputSchema, RefusedSchema]),
  "read",
);
export const deckBullets: ToolManifest = deckTool(
  "deck.bullets",
  DeckBulletsInputSchema,
  write,
  "write",
);
export const deckPlace: ToolManifest = deckTool("deck.place", DeckPlaceInputSchema, write, "write");
export const deckSlides: ToolManifest = deckTool(
  "deck.slides",
  DeckSlidesInputSchema,
  write,
  "write",
);
export const deckTable: ToolManifest = deckTool("deck.table", DeckTableInputSchema, write, "write");
export const deckShapes: ToolManifest = deckTool(
  "deck.shapes",
  DeckShapesInputSchema,
  write,
  "write",
);
export const deckPicture: ToolManifest = deckTool(
  "deck.picture",
  DeckPictureInputSchema,
  write,
  "write",
);
export const deckStyle: ToolManifest = deckTool("deck.style", DeckStyleInputSchema, write, "write");
export const deckChart: ToolManifest = deckTool("deck.chart", DeckChartInputSchema, write, "write");
export const deckRender: ToolManifest = deckTool(
  "deck.render",
  DeckRenderInputSchema,
  z.union([DeckRenderOutputSchema, RefusedSchema]),
  "read",
);

/** In this fixed order. */
export const DECK_TOOLS: readonly ToolManifest[] = [
  deckRead,
  deckBullets,
  deckPlace,
  deckSlides,
  deckTable,
  deckShapes,
  deckPicture,
  deckStyle,
  deckChart,
  deckRender,
];

/** The five shared text tools as a deck-only session serves them: the deck's fields only. */
export const DECK_SHARED: readonly ToolManifest[] = [
  {
    ...docSearch,
    input: DeckSearchInputSchema,
    output: z.union([DeckSearchOutputSchema, RefusedSchema]),
  },
  { ...docEdit, input: DeckEditInputSchema, output: write },
  { ...docInsert, input: DeckInsertInputSchema, output: write },
  { ...docDelete, input: DeckDeleteInputSchema, output: write },
  { ...docFormat, input: DeckFormatInputSchema, output: write },
];
const either = z.union([WriteResultSchema, write]);
/** The same five in a session that also holds a Word file: both sets of fields. */
export const MIXED_SHARED: readonly ToolManifest[] = [
  { ...docSearch, output: z.union([docSearch.output, DeckSearchOutputSchema]) },
  { ...docEdit, input: DeckEditInputSchema, output: either },
  { ...docInsert, input: MixedInsertInputSchema, output: either },
  { ...docDelete, input: DeckDeleteInputSchema, output: either },
  { ...docFormat, input: MixedFormatInputSchema, output: either },
];
/** doc.revert and doc.check in a session that holds a deck and no Word file, with the outputs a deck returns. */
export const DECK_REVERT: ToolManifest = { ...docRevert, output: write };
export const DECK_CHECK: ToolManifest = {
  ...docCheck,
  output: z.union([DeckCheckReportSchema, RefusedSchema]),
};
export const DECK_FINISH: ToolManifest = docFinish;
