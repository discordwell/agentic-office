// doc.compare: the change list between two versions of one document, each a version id or the turn's draft. It reads
// and writes nothing else.
import { z } from "zod";
import {
  SourceAnchorSchema,
  type Schema,
  type SourceAnchor,
  type ToolManifest,
} from "@agentic-office/tools";
import type { FileId } from "@agentic-office/types";
import { ChangeListSchema, type ChangeList } from "../compare.ts";
import { RefusedSchema, type Refused } from "../receipt.ts";
import { FileIdSchema, opt } from "../schemas.ts";
import { engineTool } from "./common.ts";

/** What `before` and `after` take besides a version id. */
export const DRAFT_VERSION = "draft";

export interface CompareInput {
  readonly doc?: string;
  /** A version id, or "draft". Default: the version the turn's draft started from. */
  readonly before?: string;
  /** A version id, or "draft". Default: "draft". */
  readonly after?: string;
}
/** One side as the call compared it: a version id, or the draft with the version it started from. */
export interface ComparedVersion {
  readonly version: string;
  readonly draft: boolean;
}
export interface CompareOutput {
  readonly doc: string;
  readonly file: FileId;
  readonly before: ComparedVersion;
  readonly after: ComparedVersion;
  readonly list: ChangeList;
  /** Each anchor the list names, with the version that holds it. */
  readonly sources: readonly SourceAnchor[];
}

export const CompareInputSchema: Schema<CompareInput> = z.strictObject({
  doc: opt(z.string()),
  before: opt(z.string()),
  after: opt(z.string()),
});
const ComparedVersionSchema: Schema<ComparedVersion> = z.strictObject({
  version: z.string(),
  draft: z.boolean(),
});
export const CompareOutputSchema: Schema<CompareOutput> = z.strictObject({
  doc: z.string(),
  file: FileIdSchema,
  before: ComparedVersionSchema,
  after: ComparedVersionSchema,
  list: ChangeListSchema,
  sources: z.array(SourceAnchorSchema),
});

export const docCompare: ToolManifest<CompareInput, CompareOutput | Refused> = engineTool<
  CompareInput,
  CompareOutput | Refused
>({
  name: "doc.compare",
  input: CompareInputSchema,
  output: z.union([CompareOutputSchema, RefusedSchema]),
  risk: "read",
  returnsFacts: true,
});
