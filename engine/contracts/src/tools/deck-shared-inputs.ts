// The deck forms of the shared text tools' wire schemas: doc.edit, doc.insert, doc.delete, doc.format and doc.search in
// a deck-only session, and with the Word form's fields in a session that also holds a Word file. Each stays one flat
// object at the root.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import { BOX_FRAMES, type BoxFrame } from "@agentic-office/types";
import { HexColorSchema, ParagraphBorderSchema, ScriptSchema, ShadeSchema } from "../ops.ts";
import { NewBulletSchema, opt } from "../schemas.ts";
import type { Length } from "./deck-inputs.ts";
import type { FormatItem } from "./format.ts";
import type { EditItem, InsertItem, SearchQuery } from "./inputs.ts";

/** doc.edit on a deck: `slide`, and `anchor` optional in arm pa-text. */
export interface DeckEditItem extends Omit<EditItem, "anchor"> {
  readonly anchor?: string;
  readonly slide?: number;
}
export interface DeckEditInput {
  readonly doc?: string;
  readonly base: number;
  readonly edits: readonly DeckEditItem[];
  readonly note?: string;
}
export interface DeckInsertItem extends InsertItem {
  readonly level?: number;
  /** "none": no bullet where its level draws one; "1.", "1)", "a." or "a)": numbered from there. */
  readonly bullet?: string;
  /** With where "all": the cell's paragraph of this number, from 1, stays here as it is, `text` its words. */
  readonly keep?: number;
}
export interface DeckInserted {
  /** "all", for a table cell: its paragraphs become the blocks, those `keep` names as they are, its others gone. */
  readonly where: "before" | "after" | "start" | "end" | "all";
  readonly anchor: string;
  readonly blocks: readonly DeckInsertItem[];
  readonly box?: {
    readonly x: Length;
    readonly y: Length;
    readonly w?: Length;
    readonly h?: Length;
    readonly like?: string;
    /** The size in points its words are set to next: it takes the look of the deck's words nearest that size. */
    readonly wordsPt?: number;
    /** What it is given next, for which it keeps its height. */
    readonly framed?: BoxFrame;
    /** It is added though the slide has an empty placeholder its words could go in. */
    readonly beside?: boolean;
  };
}
export interface DeckInsertInput extends DeckInserted {
  readonly doc?: string;
  readonly base: number;
  /** Paragraphs or text boxes for other places, in the same call. */
  readonly also?: readonly DeckInserted[];
  readonly note?: string;
}
export interface DeckDeleteInput {
  readonly doc?: string;
  readonly base: number;
  /** `alone`: a bullet without its sub-bullets, which stay where they are. */
  readonly targets: readonly { readonly anchor: string; readonly expect: string; readonly alone?: boolean }[];
  readonly note?: string;
}
export interface DeckFormatItem extends FormatItem {
  readonly color?: string;
  readonly departure?: boolean;
}
export interface DeckFormatInput {
  readonly doc?: string;
  readonly base: number;
  readonly formats: readonly DeckFormatItem[];
  readonly note?: string;
}
export interface DeckSearchInput {
  readonly doc?: string;
  readonly query: SearchQuery;
  readonly within?: string;
  readonly limit?: number;
}

const doc = opt(z.string());
const base = z.number().int().min(0);
const note = opt(z.string());
const length = z.union([z.number(), z.string()]);
const level = z.number().int();
/** In a deck-only session: no Word-only field. In a session with a Word file too, these join the Word form's. */
const deckEditFields = {
  expect: z.string(),
  replace: z.string(),
  occurrence: opt(z.number().int().min(1)),
  exact: opt(z.boolean()),
  slide: opt(z.number().int().min(1)),
};
export const DeckEditInputSchema: Schema<DeckEditInput> = z.strictObject({
  doc,
  base,
  edits: z.array(z.strictObject({ anchor: z.string(), ...deckEditFields })),
  note,
});
export const DeckDeleteInputSchema: Schema<DeckDeleteInput> = z.strictObject({
  doc,
  base,
  targets: z.array(z.strictObject({ anchor: z.string(), expect: z.string(), alone: opt(z.boolean()) })),
  note,
});
/** pa-text (T1): `anchor` optional. */
export const DeckEditInputByTextSchema: Schema<DeckEditInput> = z.strictObject({
  doc,
  base,
  edits: z.array(z.strictObject({ anchor: opt(z.string()), ...deckEditFields })),
  note,
});
const boxSchema = z.strictObject({
  x: length,
  y: length,
  w: opt(length),
  h: opt(length),
  like: opt(z.string()),
  wordsPt: opt(z.number().positive()),
  framed: opt(z.enum(BOX_FRAMES)),
  beside: opt(z.boolean()),
});
const inserted = {
  where: z.enum(["before", "after", "start", "end", "all"]),
  anchor: z.string(),
  blocks: z.array(
    z.strictObject({
      text: opt(z.string()),
      level: opt(level),
      like: opt(z.string()),
      bullet: opt(NewBulletSchema),
      keep: opt(z.number().int().min(1)),
    }),
  ),
  box: opt(boxSchema),
};
export const DeckInsertInputSchema: Schema<DeckInsertInput> = z.strictObject({
  doc,
  base,
  ...inserted,
  also: opt(z.array(z.strictObject(inserted))),
  note,
});
/** A session with a Word file and a deck: the Word insert with the deck's fields. */
export const MixedInsertInputSchema: Schema<DeckInsertInput> = z.strictObject({
  doc,
  base,
  where: z.enum(["before", "after", "start", "end"]),
  anchor: z.string(),
  blocks: z.array(
    z.strictObject({
      text: opt(z.string()),
      cells: opt(z.array(z.string())),
      rows: opt(z.array(z.array(z.string()))),
      like: opt(z.string()),
      widths: opt(z.array(z.number().positive())),
      tableStyle: opt(z.string()),
      level: opt(level),
      bullet: opt(NewBulletSchema),
    }),
  ),
  box: opt(boxSchema),
  note,
});
export const DeckFormatInputSchema: Schema<DeckFormatInput> = z.strictObject({
  doc,
  base,
  formats: z.array(
    z.strictObject({
      action: z.enum(["style", "list", "run"]),
      anchor: z.string(),
      expect: opt(z.string()),
      occurrence: opt(z.number().int().min(1)),
      exact: opt(z.boolean()),
      bold: opt(z.boolean()),
      italic: opt(z.boolean()),
      underline: opt(z.boolean()),
      strike: opt(z.boolean()),
      script: opt(ScriptSchema),
      color: opt(z.string()),
      departure: opt(z.boolean()),
    }),
  ),
  note,
});
/** A session with a Word file and a deck: the Word format with `color` and `departure`. */
export const MixedFormatInputSchema: Schema<DeckFormatInput> = z.strictObject({
  doc,
  base,
  formats: z.array(
    z.strictObject({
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
      border: opt(ParagraphBorderSchema),
      borderColor: opt(HexColorSchema),
      shade: opt(ShadeSchema),
      tableStyle: opt(z.string()),
      borders: opt(z.enum(["none", "light", "single"])),
      color: opt(z.string()),
      departure: opt(z.boolean()),
    }),
  ),
  note,
});
/** In a deck-only session a query is text or a regex; a paragraph style is Word's. */
export const DeckSearchInputSchema: Schema<DeckSearchInput> = z.strictObject({
  doc,
  query: z.strictObject({
    text: opt(z.string()),
    regex: opt(z.string()),
    exact: opt(z.boolean()),
    ignoreCase: opt(z.boolean()),
  }),
  within: opt(z.string()),
  limit: opt(z.number().int().min(1)),
});
