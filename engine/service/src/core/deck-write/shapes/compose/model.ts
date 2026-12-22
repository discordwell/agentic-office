// What a composed op's planner and drawer share: the op in its slide's context, and one scale's trial.
import type { AddShapes, ShapeWords } from "@agentic-office/types";
import type { Placed } from "../../content-area.ts";
import type { DeckWork } from "../../work.ts";
import type { Px } from "../xml.ts";
import type { FrameSized } from "./frames.ts";
import type { Sized } from "./needs.ts";
import type { StepsSized } from "./steps.ts";

export interface ComposeCtx {
  readonly w: DeckWork;
  readonly op: AddShapes;
  readonly index: number;
  readonly at: Placed;
  readonly x: Px;
  /** Its cards' markers and chips stand beside their first lines (card.ts). */
  readonly tight?: boolean;
}

/** One row at a scale: its title's height, its parts' needs, and the height it needs. */
export interface RowSized {
  readonly title: ShapeWords | null;
  readonly titleH: number;
  readonly parts: readonly (Sized | StepsSized | FrameSized)[];
  readonly natural: number;
  readonly share: number | null;
}

export interface Trial {
  readonly k: number;
  readonly rows: readonly RowSized[];
  readonly total: number;
  readonly widows: readonly string[];
  /** A word is wider than its card or its step's column, and breaks inside itself. */
  readonly broken: boolean;
}

export const isSteps = (s: Sized | StepsSized | FrameSized): s is StepsSized => "dateLines" in s;
export const isFrame = (s: Sized | StepsSized | FrameSized): s is FrameSized => "frame" in s;
