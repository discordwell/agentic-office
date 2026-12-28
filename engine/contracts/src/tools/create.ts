// doc.create: a new file in the session, written by the core from its format's starter, with its first read.
// Everything after it goes through the format's own write tools. The workbook session makes .xlsx, the deck session
// .pptx.
import { z } from "zod";
import type { Schema, ToolManifest } from "@agentic-office/tools";
import type { DraftRev, FileId } from "@agentic-office/types";
import { CREATE_FORMATS, type CreateFormat } from "../codes.ts";
import { DeckProjectionSchema, type DeckProjection } from "../deck/projection.ts";
import { RefusedSchema } from "../receipt.ts";
import { DraftRevSchema, FileIdSchema, opt } from "../schemas.ts";
import { engineTool } from "./common.ts";

/**
 * Flat at the root, so every model API accepts it. `name`: the file's name without a folder, with or without the
 * extension.
 */
export interface CreateInput {
  readonly format: CreateFormat;
  readonly name: string;
}
export const CreateInputSchema: Schema<CreateInput> = z.strictObject({
  format: z.enum(CREATE_FORMATS),
  name: z.string(),
});

/** A new Word file's page size: DocPolicy.newPage, Letter when it names none. */
export type NewPage = "letter" | "a4";
/** The formats the workbook session makes. */
export const WORKBOOK_CREATES: readonly CreateFormat[] = ["xlsx"];

/**
 * A new workbook and its first read. `sheets`: each sheet in tab order with its used range, "" when it holds no
 * cell; the starter's is one empty Sheet1. `draft` is the base of the first write. Its writes are kept at once.
 */
export interface SheetCreateOutput {
  readonly doc: string;
  readonly file: FileId;
  readonly format: "xlsx";
  readonly draft: DraftRev;
  readonly sheets: readonly { readonly name: string; readonly used: string }[];
}
export const SheetCreateOutputSchema: Schema<SheetCreateOutput> = z.strictObject({
  doc: z.string(),
  file: FileIdSchema,
  format: z.literal("xlsx"),
  draft: DraftRevSchema,
  sheets: z.array(z.strictObject({ name: z.string(), used: z.string() })),
});

/** doc.create as a workbook session holds it. */
export const WORKBOOK_CREATE: ToolManifest = engineTool({
  name: "doc.create",
  input: CreateInputSchema,
  output: z.union([SheetCreateOutputSchema, RefusedSchema]),
  risk: "write",
  returnsFacts: true,
});

/** The formats the deck session makes. */
export const DECK_CREATES: readonly CreateFormat[] = ["pptx"];

/** The starter themes a new deck is made in, the default first. */
export const DECK_THEMES = ["slate", "harbor", "ember", "ink"] as const;
export type DeckTheme = (typeof DECK_THEMES)[number];
/** doc.create's input in a deck session: CreateInput, the theme (slate when none is sent) and the footer every content
 * slide shows beside its number (none when none is sent). */
export interface DeckCreateInput extends CreateInput {
  readonly theme?: DeckTheme;
  readonly footer?: string;
}
export const DeckCreateInputSchema: Schema<DeckCreateInput> = z.strictObject({
  format: z.enum(CREATE_FORMATS),
  name: z.string(),
  theme: opt(z.enum(DECK_THEMES)),
  footer: opt(z.string()),
});

/**
 * A new deck and its first read. `read`: the deck as deck.read shows it, with every layout of its master and slide 1,
 * the title slide, whose kicker, title and subtitle are empty. `draft` is the base of the first write. Its writes are kept at
 * once.
 */
export interface DeckCreateOutput {
  readonly doc: string;
  readonly file: FileId;
  readonly format: "pptx";
  readonly draft: DraftRev;
  readonly read: DeckProjection;
}
export const DeckCreateOutputSchema: Schema<DeckCreateOutput> = z.strictObject({
  doc: z.string(),
  file: FileIdSchema,
  format: z.literal("pptx"),
  draft: DraftRevSchema,
  read: DeckProjectionSchema,
});

/** doc.create as a deck session holds it, with the deck's input. */
export const DECK_CREATE: ToolManifest = engineTool({
  name: "doc.create",
  input: DeckCreateInputSchema,
  output: z.union([DeckCreateOutputSchema, RefusedSchema]),
  risk: "write",
  returnsFacts: true,
});
