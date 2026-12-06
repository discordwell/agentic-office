// doc.fill: fill a template by name. Content controls first, then MERGEFIELDs, then {{name}} tags.
import { z } from "zod";
import type { Schema, ToolManifest } from "@agentic-office/tools";
import { WriteResultSchema, type WriteResult } from "../receipt.ts";
import { opt } from "../schemas.ts";
import { engineTool } from "./common.ts";

/** One name to fill. `text` for an inline control, a merge field or a tag; `blocks` for a block control. */
export interface FillItem {
  readonly name: string;
  readonly text?: string;
  readonly blocks?: readonly { readonly text: string; readonly like?: string }[];
  /** 1-based: fill only this match of the name. Default: every match. */
  readonly occurrence?: number;
}
/** Flat at the root, so every model API accepts it. All or none. */
export interface FillInput {
  readonly doc?: string;
  readonly base: number;
  readonly fills: readonly FillItem[];
  readonly note?: string;
}

export const FillItemSchema: Schema<FillItem> = z.strictObject({
  name: z.string(),
  text: opt(z.string()),
  blocks: opt(z.array(z.strictObject({ text: z.string(), like: opt(z.string()) }))),
  occurrence: opt(z.number().int().min(1)),
});
export const FillInputSchema: Schema<FillInput> = z.strictObject({
  doc: opt(z.string()),
  base: z.number().int().min(0),
  fills: z.array(FillItemSchema),
  note: opt(z.string()),
});

export const docFill: ToolManifest<FillInput, WriteResult> = engineTool<FillInput, WriteResult>({
  name: "doc.fill",
  input: FillInputSchema,
  output: WriteResultSchema,
  risk: "write",
  returnsFacts: false,
});
