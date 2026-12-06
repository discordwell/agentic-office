// Word's types under the turn kernel: its draft state and its batch. The state carries what the turn's receipts
// declared, since the checks judge a draft against it, so a trial's copy keeps its own.
import type { ClaimJudging, DocState, DraftView, OpBatch } from "@agentic-office/contracts";
import type { AnchorId, OpId, PartName } from "@agentic-office/types";
import type { Draft, KernelState } from "../kernel/state.ts";

export interface WordState {
  readonly doc: DocState;
  /** The accepted text each block the receipts name holds now; null: deleted. */
  readonly declared: ReadonlyMap<AnchorId, string | null>;
  /** The blocks each op created, in the order of its blocks (OpEffect.inserted). A replay mints them again. */
  readonly created: ReadonlyMap<OpId, readonly AnchorId[]>;
  /** The parts the turn's writes changed. */
  readonly parts: ReadonlySet<PartName>;
  /** On a file doc.create made this turn: its empty starter paragraph, the tool's and not the agent's. */
  readonly starter?: AnchorId;
}

/** A core path, "ops[i].field", as the field the caller sent. */
export type CallerPath = (core: string) => string;

/** A batch with the path of each core issue's field as the caller sent it. Absent: the core's "ops[i]". */
export interface DocBatch {
  readonly batch: OpBatch;
  readonly path?: CallerPath;
}

export interface WordParts {
  readonly state: WordState;
  readonly batch: DocBatch;
  readonly target: AnchorId;
  readonly format: "docx";
}
export type WordView = DraftView<WordState, AnchorId, "docx">;
export type WordClaim = ClaimJudging<WordState, AnchorId, "docx">;
export type WordKernel = KernelState<WordParts>;
export type WordDoc = Draft<WordParts>;

/** A document opened with no write yet: nothing declared, created or changed. */
export const fresh = (doc: DocState): WordState => ({
  doc,
  declared: new Map(),
  created: new Map(),
  parts: new Set(),
});
