// doc.create: a new file in the session, written by the core from its format's starter, with its first read.
// Everything after it goes through the format's own write tools. The Word session makes .docx, the workbook session
// .xlsx, the deck session .pptx.
import { z } from "zod";
import type { Schema, ToolManifest } from "@agentic-office/tools";
import type { AnchorId, DraftRev, FileId } from "@agentic-office/types";
import { CREATE_FORMATS, type CreateFormat } from "../codes.ts";
import { DeckProjectionSchema, type DeckProjection } from "../deck/projection.ts";
import { RefusedSchema, type Refused } from "../receipt.ts";
import { AnchorIdSchema, DraftRevSchema, FileIdSchema, opt } from "../schemas.ts";
import { engineTool } from "./common.ts";
import { DocOutlineSchema, type DocOutline } from "./outputs.ts";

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
/** The formats the Word session makes; format_not_served names them. */
export const WORD_CREATES: readonly CreateFormat[] = ["docx"];

/**
 * The new file and its first read. `doc` is the name later calls take. `empty`: the starter's one paragraph, empty,
 * in Normal. `styles`: the paragraph and table styles the file defines, by the names a read shows. Its writes this
 * turn are direct, since a new file has nothing to track against.
 */
export interface CreateOutput {
  readonly doc: string;
  readonly file: FileId;
  readonly format: "docx";
  readonly page: NewPage;
  readonly empty: AnchorId;
  readonly styles: readonly string[];
  readonly outline: DocOutline;
}
export const CreateOutputSchema: Schema<CreateOutput> = z.strictObject({
  doc: z.string(),
  file: FileIdSchema,
  format: z.literal("docx"),
  page: z.enum(["letter", "a4"]),
  empty: AnchorIdSchema,
  styles: z.array(z.string()),
  outline: DocOutlineSchema,
});

export const docCreate: ToolManifest<CreateInput, CreateOutput | Refused> = engineTool<
  CreateInput,
  CreateOutput | Refused
>({
  name: "doc.create",
  input: CreateInputSchema,
  output: z.union([CreateOutputSchema, RefusedSchema]),
  risk: "write",
  returnsFacts: true,
});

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

/** doc.create as a workbook session holds it: the same tool and input, with the workbook's output. */
export const WORKBOOK_CREATE: ToolManifest = {
  ...docCreate,
  output: z.union([SheetCreateOutputSchema, RefusedSchema]),
};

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

/** doc.create as a deck session serves it: the same tool with the deck's input. */
export const DECK_CREATE: ToolManifest = {
  ...docCreate,
  input: DeckCreateInputSchema,
  output: z.union([DeckCreateOutputSchema, RefusedSchema]),
};
