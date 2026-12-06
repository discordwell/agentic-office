// The fill's own shapes: the turn's base as opened, the live fills, a field's value as /V stores it, and the
// writes one update holds. session/pdf builds the receipt's facts from these.
import type {
  ChangeWhy,
  FieldModel,
  PdfRepairRule,
  RefusalReason,
} from "@agentic-office/contracts";
import type { DraftRev, OpId, PdfOp } from "@agentic-office/types";
import type { ObjectDoc } from "../objects/index.ts";
import type { PdfModel } from "../read/index.ts";
import type { Drawing } from "./appearance.ts";

export type FillOp = Extract<PdfOp, { readonly op: "fill" }>;
/** One fill of the turn, with the op id its proposal entry carries. */
export interface FillStep {
  readonly op: OpId;
  readonly fill: FillOp;
}
/** The version the turn started from: every update is rebuilt from it. */
export interface FillBase {
  readonly doc: ObjectDoc;
  readonly model: PdfModel;
}
/** The call a refusal's corrected readings copy: the batch as the agent sent it, and its base. */
export interface FillCall {
  readonly base: DraftRev;
  /** The tool's input as sent; null for a replay, whose readings name the one field alone. */
  readonly input: Readonly<Record<string, unknown>> | null;
}

/** A value as /V stores it. A cleared text field stores "", a cleared button /Off, a cleared choice no export. */
export type Stored =
  | { readonly k: "text"; readonly text: string }
  | { readonly k: "state"; readonly state: string }
  | { readonly k: "chosen"; readonly exports: readonly string[] };

/** One field the update writes: a named fill, a field sharing its XFA node, or a recomputed total. */
export interface FieldWrite {
  readonly op: OpId | null;
  readonly field: FieldModel;
  readonly stored: Stored;
  /** What its widgets draw; null for a box or button, whose own appearances stay. */
  readonly drawing: Drawing | null;
  readonly why: Extract<ChangeWhy, "fill" | "xfa_shared" | "calculation">;
  readonly repaired: { readonly rule: PdfRepairRule; readonly sent: string } | null;
}

/** A refusal and the batch item it names, or null for the batch as a whole. */
export interface FillRefused {
  readonly ok: false;
  readonly reason: RefusalReason;
  readonly index: number | null;
}

export const refused = (reason: RefusalReason, index: number | null = null): FillRefused => ({
  ok: false,
  reason,
  index,
});

export const sameStored = (a: Stored, b: Stored): boolean => {
  if (a.k === "text" && b.k === "text") return a.text === b.text;
  if (a.k === "state" && b.k === "state") return a.state === b.state;
  if (a.k === "chosen" && b.k === "chosen")
    return a.exports.length === b.exports.length && a.exports.every((e, i) => e === b.exports[i]);
  return false;
};

/** A stored value as /V holds it in text: a state's name with its slash, a choice's exports joined. */
export function storedText(s: Stored): string {
  if (s.k === "text") return s.text;
  if (s.k === "state") return s.state;
  return s.exports.join(", ");
}

export const isEmpty = (s: Stored): boolean =>
  (s.k === "text" && s.text === "") ||
  (s.k === "state" && s.state === "/Off") ||
  (s.k === "chosen" && s.exports.length === 0);

/** Empty to a person: nothing, or blanks alone, which every view prints as empty, so no guard asks for them back. */
export const isBlank = (s: Stored): boolean =>
  isEmpty(s) ||
  (s.k === "text" && s.text.trim() === "") ||
  (s.k === "chosen" && s.exports.every((e) => e.trim() === ""));
