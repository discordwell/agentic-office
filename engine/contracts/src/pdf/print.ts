// The print settings a Word file, workbook, deck or picture is drawn as PDF pages with, as a page list's op and pdf.pages's
// input carry them (types: PrintSettings).
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import type { DeckPages, PrintSettings } from "@agentic-office/types";

const perPage = z.union([
  z.literal(1),
  z.literal(2),
  z.literal(3),
  z.literal(4),
  z.literal(6),
  z.literal(9),
]);

const DeckPagesSchema: Schema<DeckPages> = z.union([
  z.strictObject({ as: z.literal("slides") }),
  z.strictObject({
    as: z.literal("handout"),
    perPage,
    lines: z.boolean(),
    paper: z.nullable(z.enum(["A4", "Letter"])),
  }),
  z.strictObject({ as: z.literal("notes") }),
]);

export const PrintSettingsSchema: Schema<PrintSettings> = z.union([
  z.strictObject({ kind: z.literal("deck"), pages: DeckPagesSchema, hidden: z.boolean() }),
  z.strictObject({
    kind: z.literal("workbook"),
    sheets: z.nullable(z.array(z.string().min(1)).min(1)),
    asSet: z.boolean(),
  }),
  z.strictObject({ kind: z.literal("word"), withChanges: z.boolean() }),
  z.strictObject({ kind: z.literal("picture"), paper: z.nullable(z.enum(["A4", "Letter"])) }),
]);
