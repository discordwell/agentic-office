// What a format operation plans to write and declares, shared by the style and list planner (format.ts) and the run
// planner (format-runs.ts).
import type { FormatEffect, ReceiptNote } from "@agentic-office/contracts";
import type { FormatOp, OpId } from "@agentic-office/types";
import type { ParagraphFormat, RunFormat } from "../revisions/write/index.ts";
import type { Definition } from "../styles/define.ts";
import type { Named, WPara } from "../wml/index.ts";
import type { Layout } from "./layout.ts";
import type { Follow } from "./style-copies.ts";
import type { Target } from "./targets.ts";

/** A run format's writes: the span in the block's match text and, per run, the part of the span it holds. */
export interface RunsPlan {
  readonly layout: Layout;
  readonly from: number;
  readonly to: number;
  readonly format: RunFormat;
  /**
   * The runs (token indexes) that change, each with the span's part inside it and that part's words; `whole`: an atom's
   * run, all of it.
   */
  readonly runs: readonly {
    readonly run: number;
    readonly from: number;
    readonly to: number;
    readonly text?: string;
    readonly whole?: boolean;
  }[];
}

export interface FormatPlan {
  readonly k: "format";
  readonly index: number;
  readonly op: OpId;
  readonly target: Target;
  readonly para: WPara;
  /** The story's elements, where the paragraph is. */
  readonly n: Named;
  readonly paragraph: ParagraphFormat | null;
  readonly runs: RunsPlan | null;
  /** The face of the paragraph's own mark (format-mark.ts); null where the operation sets none. */
  readonly mark: RunFormat | null;
  /** What the effect guard finds after the write, less the op and the anchor. */
  readonly declared: Omit<FormatEffect, "op" | "anchor">;
  readonly notes: readonly ReceiptNote[];
  /** Definitions the write adds untracked: a built-in style, a new list (styles/define.ts). */
  readonly defines?: readonly Definition[];
  /** The runs and marks anywhere in the document that go along with a style's new face (style-copies.ts). */
  readonly follows?: readonly Follow[];
}

export function formatPlan(
  op: FormatOp,
  index: number,
  t: Target,
  n: Named,
  p: WPara,
  rest: Pick<FormatPlan, "declared"> &
    Partial<Pick<FormatPlan, "paragraph" | "runs" | "mark" | "notes" | "defines" | "follows">>,
): FormatPlan {
  return {
    k: "format",
    index,
    op: 0 as OpId,
    target: t,
    para: p,
    n,
    paragraph: rest.paragraph ?? null,
    runs: rest.runs ?? null,
    mark: rest.mark ?? null,
    declared: rest.declared,
    notes: rest.notes ?? [],
    ...(rest.defines === undefined ? {} : { defines: rest.defines }),
    ...(rest.follows === undefined ? {} : { follows: rest.follows }),
  };
}
