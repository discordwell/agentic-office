import type { ToolManifest } from "@agentic-office/tools";
import { docCheck } from "./check.ts";
import { docComment } from "./comment.ts";
import { docCompare } from "./compare.ts";
import { docCreate } from "./create.ts";
import { docDelete } from "./delete.ts";
import { docEdit } from "./edit.ts";
import { docFill } from "./fill.ts";
import { docFinish } from "./finish.ts";
import { docFormat } from "./format.ts";
import { docInsert } from "./insert.ts";
import { docOutline } from "./outline.ts";
import { docRead } from "./read.ts";
import { docRevert } from "./revert.ts";
import { docRender } from "./render.ts";
import { docReview } from "./review.ts";
import { docSearch } from "./search.ts";

export * from "./inputs.ts";
export * from "./outputs.ts";
export * from "./arm-inputs.ts";
export { docFinishBuilt, withClosing } from "./finish-built.ts";
export { FillInputSchema, FillItemSchema, type FillInput, type FillItem } from "./fill.ts";
export { ReviewOutputSchema, type ReviewOutput } from "./review.ts";
export {
  RENDER_IMAGES,
  RENDER_LONG_SIDE_PX,
  RenderInputSchema,
  type RenderInput,
} from "./render.ts";
export {
  FormatInputSchema,
  FormatItemSchema,
  type FormatInput,
  type FormatItem,
} from "./format.ts";
export {
  CompareInputSchema,
  CompareOutputSchema,
  DRAFT_VERSION,
  type ComparedVersion,
  type CompareInput,
  type CompareOutput,
} from "./compare.ts";
export {
  CreateInputSchema,
  CreateOutputSchema,
  DECK_CREATE,
  DECK_CREATES,
  DECK_THEMES,
  DeckCreateInputSchema,
  DeckCreateOutputSchema,
  SheetCreateOutputSchema,
  WORD_CREATES,
  WORKBOOK_CREATE,
  WORKBOOK_CREATES,
  type CreateInput,
  type CreateOutput,
  type DeckCreateInput,
  type DeckCreateOutput,
  type DeckTheme,
  type NewPage,
  type SheetCreateOutput,
} from "./create.ts";
export {
  docCheck,
  docComment,
  docCompare,
  docCreate,
  docDelete,
  docEdit,
  docFill,
  docFinish,
  docFormat,
  docInsert,
  docOutline,
  docRead,
  docRender,
  docRevert,
  docReview,
  docSearch,
};

/**
 * The fifteen tools of the engine's Word table, in a fixed order. No model reads them: createDocTools binds them by
 * name, and ao's folder expresses their operations.
 */
export const DOC_TOOLS: readonly ToolManifest[] = [
  docOutline,
  docRead,
  docSearch,
  docEdit,
  docInsert,
  docDelete,
  docRevert,
  docCheck,
  docFinish,
  docReview,
  docComment,
  docCompare,
  docFormat,
  docFill,
  docCreate,
];
