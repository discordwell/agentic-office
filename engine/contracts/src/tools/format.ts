// doc.format: a paragraph style, list membership, run formatting, or a paragraph's spacing, each recorded as a
// formatting revision in tracked mode. A built-in style the document lacks is added, a new list is made, and a style's
// spacing is changed, each definition untracked as Word writes it.
import { z } from "zod";
import type { ParagraphBorder } from "@agentic-office/types";
import type { Schema, ToolManifest } from "@agentic-office/tools";
import { HexColorSchema, ParagraphBorderSchema, ScriptSchema, ShadeSchema } from "../ops.ts";
import { WriteResultSchema, type WriteResult } from "../receipt.ts";
import { opt } from "../schemas.ts";
import { engineTool } from "./common.ts";

/**
 * One format, by action. style: `style`, and `clear`. list: `like` (default the block's own list), `level`,
 * `kind` for a new list, or `remove`. run: the span `expect` (default the whole block) with `occurrence` and
 * `exact`, and any of the marks, `characterStyle` (null removes it) and `clear`. paragraph: any of the spacing
 * fields, `border` with `borderColor`, `shade`, and `toStyle`. table: `tableStyle` and `borders`, at a table's anchor.
 */
export interface FormatItem {
  readonly action: "style" | "list" | "run" | "paragraph" | "table";
  readonly anchor: string;
  readonly style?: string;
  readonly clear?: boolean;
  readonly like?: string;
  readonly level?: number;
  readonly remove?: boolean;
  readonly kind?: "bullet" | "number";
  readonly expect?: string;
  readonly occurrence?: number;
  readonly exact?: boolean;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: boolean;
  readonly strike?: boolean;
  readonly script?: "superscript" | "subscript" | "baseline";
  readonly characterStyle?: string | null;
  /** Points. */
  readonly spaceBefore?: number;
  readonly spaceAfter?: number;
  /** Lines. */
  readonly lineSpacing?: number;
  readonly keepWithNext?: boolean;
  readonly align?: "left" | "center" | "right" | "justify";
  readonly toStyle?: boolean;
  /** With toStyle: the style's font face, size in points, and colour (six hex digits); `bold` and `italic` too. */
  readonly font?: string;
  readonly size?: number;
  readonly color?: string;
  readonly border?: ParagraphBorder;
  readonly borderColor?: string;
  readonly shade?: string;
  readonly tableStyle?: string;
  readonly borders?: "none" | "light" | "single";
  /** At a table's or a row's anchor: false keeps each row whole on one page. */
  readonly breakAcrossPages?: boolean;
}
/** Flat at the root, so every model API accepts it. All or none, at most MAX_OPS formats. */
export interface FormatInput {
  readonly doc?: string;
  readonly base: number;
  readonly formats: readonly FormatItem[];
  readonly note?: string;
}

export const FormatItemSchema: Schema<FormatItem> = z.strictObject({
  action: z.enum(["style", "list", "run", "paragraph", "table"]),
  anchor: z.string(),
  style: opt(z.string()),
  clear: opt(z.boolean()),
  like: opt(z.string()),
  level: opt(z.number().int().min(0).max(8)),
  remove: opt(z.boolean()),
  kind: opt(z.enum(["bullet", "number"])),
  expect: opt(z.string()),
  occurrence: opt(z.number().int().min(1)),
  exact: opt(z.boolean()),
  bold: opt(z.boolean()),
  italic: opt(z.boolean()),
  underline: opt(z.boolean()),
  strike: opt(z.boolean()),
  script: opt(ScriptSchema),
  characterStyle: opt(z.string().nullable()),
  spaceBefore: opt(z.number().min(0).max(1584)),
  spaceAfter: opt(z.number().min(0).max(1584)),
  lineSpacing: opt(z.number().min(0.5).max(5)),
  keepWithNext: opt(z.boolean()),
  align: opt(z.enum(["left", "center", "right", "justify"])),
  toStyle: opt(z.boolean()),
  font: opt(z.string().min(1).max(64)),
  size: opt(z.number().min(1).max(1638)),
  color: opt(HexColorSchema),
  border: opt(ParagraphBorderSchema),
  borderColor: opt(HexColorSchema),
  shade: opt(ShadeSchema),
  tableStyle: opt(z.string()),
  borders: opt(z.enum(["none", "light", "single"])),
  breakAcrossPages: opt(z.boolean()),
});
export const FormatInputSchema: Schema<FormatInput> = z.strictObject({
  doc: opt(z.string()),
  base: z.number().int().min(0),
  formats: z.array(FormatItemSchema),
  note: opt(z.string()),
});

export const docFormat: ToolManifest<FormatInput, WriteResult> = engineTool<
  FormatInput,
  WriteResult
>({
  name: "doc.format",
  input: FormatInputSchema,
  output: WriteResultSchema,
  risk: "write",
  returnsFacts: false,
});
