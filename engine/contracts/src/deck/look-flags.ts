// The look flags, a part of DeckFlag: what a reader of the slides sees as unfinished, capped per read and never a
// refusal (service core/pieces/look.ts). Their schemas join DeckFlagSchema's union in projection.ts.
import { z } from "zod";
import type { Emu } from "@agentic-office/types";
import type { Schema } from "@agentic-office/tools";
import { EmuSchema } from "./model-values.ts";

export type LookFlag =
  /**
   * A title whose last line is one word (`alone`) or whose lines part a figure from its word; `wider`: how much wider
   * a box keeps them together, null when 2 in would not; `balanced`: for a word alone, the title with a ↵ (a line
   * break) for the space that gives it balanced lines, null when none does.
   */
  | {
      readonly flag: "title_break";
      readonly words: string;
      readonly alone: boolean;
      readonly wider: Emu | null;
      readonly balanced: string | null;
    }
  /**
   * A title written with a ↵ (a line break) whose part `words` wraps, so it is drawn on `lines` lines; `wider`: how
   * much wider a box sets each part on a line of its own, null when 2 in would not; `balanced`: the title with one ↵
   * that sets it on two lines, null when none does.
   */
  | {
      readonly flag: "title_wraps";
      readonly words: string;
      readonly lines: number;
      readonly wider: Emu | null;
      readonly balanced: string | null;
    }
  /** The slide's content ends `ends` from its top, and `empty` percent of the slide's height is below it. */
  | { readonly flag: "half_empty"; readonly ends: Emu; readonly empty: number }
  /** Words set at `pt` points, under 12, with room to grow; `below`: the content area left under the slide's content. */
  | { readonly flag: "small_type"; readonly pt: number; readonly below: Emu }
  /** A lone picture that leaves `empty` of its content area's width bare on one `side`; centred, it sits at `centred`. */
  | {
      readonly flag: "picture_aside";
      readonly side: "left" | "right";
      readonly empty: Emu;
      readonly centred: Emu;
    }
  /**
   * A table's column `column` (1-based, its header `header`) `w` wide for body text at most `text` wide, while the other
   * columns are about `others` wide.
   */
  | {
      readonly flag: "wide_column";
      readonly column: number;
      readonly header: string;
      readonly w: Emu;
      readonly text: Emu;
      readonly others: Emu;
    }
  /**
   * A filled box whose words and the shapes inside it cover `fills` percent of its height: under half, or under a third
   * when they sit centred; `others`: how many more boxes on the slide are as thin.
   */
  | { readonly flag: "sparse_box"; readonly fills: number; readonly others: number }
  /** A slide's notes word for word those of slide `slide`. */
  | { readonly flag: "same_notes"; readonly slide: number }
  /** A chart whose value axis draws its numbers with no separator at five digits or more, `shows` the largest. */
  | { readonly flag: "bare_axis"; readonly shows: string }
  /**
   * A bar or column chart whose value axis starts above zero, so its bars' lengths overstate their differences:
   * `starts` its minimum as the axis draws it, or null where the application starts it so for values close together.
   */
  | { readonly flag: "axis_above_zero"; readonly starts: string | null }
  /** A composed group whose words are set at `pt`, under `floor`: 14 pt, or the least the deck's own cards take. */
  | { readonly flag: "dense_pieces"; readonly pt: number; readonly floor: number }
  /** A placeholder `dx` right and `dy` down of where it sits on `slides`, the other slides of its layout, all at `at`. */
  | {
      readonly flag: "off_layout";
      readonly dx: Emu;
      readonly dy: Emu;
      readonly slides: readonly number[];
      readonly at: { readonly x: Emu; readonly y: Emu };
    };

const n = z.number().int().min(0);
const slideNumber = z.number().int().min(1);
/** The look flags' schema, a member of DeckFlagSchema's union. */
export const LookFlagSchema: Schema<LookFlag> = z.discriminatedUnion("flag", [
  z.strictObject({
    flag: z.literal("title_break"),
    words: z.string(),
    alone: z.boolean(),
    wider: z.nullable(EmuSchema),
    balanced: z.nullable(z.string()),
  }),
  z.strictObject({
    flag: z.literal("title_wraps"),
    words: z.string(),
    lines: z.number().int().min(2),
    wider: z.nullable(EmuSchema),
    balanced: z.nullable(z.string()),
  }),
  z.strictObject({ flag: z.literal("half_empty"), ends: EmuSchema, empty: n }),
  z.strictObject({ flag: z.literal("small_type"), pt: z.number().positive(), below: EmuSchema }),
  z.strictObject({
    flag: z.literal("picture_aside"),
    side: z.enum(["left", "right"]),
    empty: EmuSchema,
    centred: EmuSchema,
  }),
  z.strictObject({
    flag: z.literal("wide_column"),
    column: z.number().int().min(1),
    header: z.string(),
    w: EmuSchema,
    text: EmuSchema,
    others: EmuSchema,
  }),
  z.strictObject({ flag: z.literal("sparse_box"), fills: n, others: n }),
  z.strictObject({ flag: z.literal("same_notes"), slide: slideNumber }),
  z.strictObject({ flag: z.literal("bare_axis"), shows: z.string() }),
  z.strictObject({ flag: z.literal("axis_above_zero"), starts: z.nullable(z.string()) }),
  z.strictObject({
    flag: z.literal("dense_pieces"),
    pt: z.number().positive(),
    floor: z.number().positive(),
  }),
  z.strictObject({
    flag: z.literal("off_layout"),
    dx: EmuSchema,
    dy: EmuSchema,
    slides: z.array(slideNumber),
    at: z.strictObject({ x: EmuSchema, y: EmuSchema }),
  }),
]);
