// doc.render: the current draft's pages drawn, as text facts and layout notes, and as images where the surface
// carries them.
import { z } from "zod";
import type { Schema, ToolManifest } from "@agentic-office/tools";
import { RefusedSchema, type Refused } from "../receipt.ts";
import { RenderOutputSchema, type RenderOutput } from "../render/output.ts";
import { opt } from "../schemas.ts";
import { engineTool } from "./common.ts";

export interface RenderInput {
  readonly doc?: string;
  /** "3", "2-5" or "1,4": at most RENDER_IMAGES pages. */
  readonly pages?: string;
  readonly anchors?: readonly string[];
}

/** The most images one call draws: what `pages` and `anchors` may name. */
export const RENDER_IMAGES = 4;
/** The long side of an image, in pixels. */
export const RENDER_LONG_SIDE_PX = 1_000;

export const RenderInputSchema: Schema<RenderInput> = z.strictObject({
  doc: opt(z.string()),
  pages: opt(z.string()),
  anchors: opt(z.array(z.string())),
});

export const docRender: ToolManifest<RenderInput, RenderOutput | Refused> = engineTool<
  RenderInput,
  RenderOutput | Refused
>({
  name: "doc.render",
  input: RenderInputSchema,
  output: z.union([RenderOutputSchema, RefusedSchema]),
  risk: "read",
  returnsFacts: true,
});
