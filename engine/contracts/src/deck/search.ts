// doc.search on a deck: Word's SearchOutput with deck hits, each with its slide, its piece and the piece's every
// bullet, so a write needs no read.
import { z } from "zod";
import { SourceAnchorSchema, type Schema, type SourceAnchor } from "@agentic-office/tools";
import type { AnchorId } from "@agentic-office/types";
import { AnchorIdSchema } from "../schemas.ts";
import { SearchQuerySchema, type SearchQuery } from "../tools/inputs.ts";
import {
  DeckHeaderSchema,
  PieceViewSchema,
  SlideLineSchema,
  type DeckHeader,
  type PieceView,
  type SlideLine,
} from "./projection.ts";

const n = z.number().int().min(0);
const slideNumber = z.number().int().min(1);
/** doc.search on a deck: Word's SearchOutput with deck hits. */
export interface DeckSearchOutput {
  readonly header: DeckHeader;
  readonly query: SearchQuery;
  readonly within: AnchorId | null;
  readonly searched: "whole_deck";
  readonly notSearched: readonly {
    readonly construct: "chart" | "smartart" | "ole";
    readonly count: number;
    readonly slides: readonly number[];
  }[];
  /** Exact, even when hits are cut. */
  readonly total: number;
  readonly hits: readonly {
    readonly anchor: AnchorId;
    readonly slide: SlideLine;
    readonly piece: AnchorId;
    readonly role: string;
    readonly before: string;
    readonly match: string;
    readonly after: string;
  }[];
  /** Every matched piece whole, so expect needs no read. */
  readonly pieces: readonly PieceView[];
  readonly complete: boolean;
  readonly sources: readonly SourceAnchor[];
}

export const DeckSearchOutputSchema: Schema<DeckSearchOutput> = z.strictObject({
  header: DeckHeaderSchema,
  query: SearchQuerySchema,
  within: z.nullable(AnchorIdSchema),
  searched: z.literal("whole_deck"),
  notSearched: z.array(
    z.strictObject({
      construct: z.enum(["chart", "smartart", "ole"]),
      count: n,
      slides: z.array(slideNumber),
    }),
  ),
  total: n,
  hits: z.array(
    z.strictObject({
      anchor: AnchorIdSchema,
      slide: SlideLineSchema,
      piece: AnchorIdSchema,
      role: z.string(),
      before: z.string(),
      match: z.string(),
      after: z.string(),
    }),
  ),
  pieces: z.array(PieceViewSchema),
  complete: z.boolean(),
  sources: z.array(SourceAnchorSchema),
});
