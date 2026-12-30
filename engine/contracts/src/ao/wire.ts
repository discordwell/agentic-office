// What an op asks and answers on the wire, parsed where it arrives.
import type { AnchorId, DocOp } from "@agentic-office/types";

/** The most citations one cite asks for: their ops, quotes included, stay under the line's 1 MiB. */
export const AO_CITES_MAX = 16;

/**
 * One citation marker of a save: the handles it names, in its order, its pin quote, and the cited words in their block,
 * as replace_text names them.
 */
export interface AoCiteAsk {
  readonly handles: readonly string[];
  readonly pinQuote: string | null;
  readonly span: {
    readonly anchor: AnchorId;
    readonly expect: string;
    readonly occurrence?: number;
  };
}

export type AoCited =
  | { readonly bindingId: string; readonly ops: readonly DocOp[] }
  | { readonly unknown: readonly string[] };
