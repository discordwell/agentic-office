// The PDF's row of FormatTypes (core-effect.ts), and what its effect guard and its turn-end checks read.
// engine/service/src/session/pdf/ implements its FormatCore.
import type { AnchorId, ObjRef, OpId, PageKey } from "@agentic-office/types";
import type { OpenLimits } from "../core.ts";
import type { PdfCard } from "./card.ts";
import type { PageMoves } from "./coordinates.ts";
import type { PdfProposalEntry } from "./batch.ts";
import type { PdfApplied } from "./receipt.ts";
import type { PdfNote } from "./receipt-notes.ts";

export type { PdfSource } from "./batch.ts";
export type { PageMoves } from "./coordinates.ts";

/**
 * The families of change: which keys of a changed object may differ from the turn's base. Declared here so the effect
 * and the service's ObjectChange (core/pdf/objects) name one union.
 */
export type ChangeWhy =
  | "fill"
  | "xfa_shared"
  | "calculation"
  | "datasets"
  | "note"
  | "edit_note"
  | "remove_note"
  /** A mark changed or put back as a caller asks, any of its keys, and the /Annots of the page it goes to or leaves. */
  | "relay"
  /** A stamp: a page's /Contents and /Resources, written as direct values. */
  | "stamp"
  | "pages"
  | "bookmark"
  /**
   * The form's XFA layer taken out of its /AcroForm, and its usage rights signature out of /Perms, by a fill that
   * writes a value its XFA data has no place for.
   */
  | "xfa_out"
  /** The /AcroForm's /NeedAppearances taken out, by a fill that leaves every field shown by its own appearance. */
  | "need_appearances_out"
  /**
   * ZapfDingbats added as /ZaDb to the form's font list, an object of its own, by a fill that ticks a box on a form
   * that keeps /NeedAppearances.
   */
  | "tick_font_in";
/**
 * What a PDF batch did, for the effect guard: the prefix the new bytes keep, every object the turn's update writes with
 * the family its keys belong to, each value both readers must read back and each appearance must show, each XFA node,
 * and the page order after it. Anything else that differs refuses with core_fault.
 */
export interface PdfEffect {
  readonly format: "pdf";
  readonly prefixBytes: number;
  readonly objects: readonly { readonly ref: ObjRef | "new"; readonly why: ChangeWhy }[];
  readonly fields: readonly {
    readonly op: OpId | null;
    readonly anchor: AnchorId;
    /** As stored in /V; null for a cleared field. */
    readonly stored: string | null;
    /** As the field's format shows it, which its appearance must draw. */
    readonly shown: string;
  }[];
  readonly nodes: readonly {
    readonly anchor: AnchorId;
    readonly path: string;
    readonly value: string;
  }[];
  readonly notes: readonly {
    readonly op: OpId;
    readonly anchor: AnchorId;
    readonly removed: boolean;
  }[];
  readonly pageOrder: readonly PageKey[];
  readonly rotations: readonly { readonly page: PageKey; readonly rotate: 0 | 90 | 180 | 270 }[];
}
/** The first effect check that fails, named as core_fault's id. */
export interface PdfEffectDiff {
  readonly check: "prefix" | "named_objects" | "readers" | "appearance" | "second_layer" | "xref";
  readonly ref: ObjRef | null;
  readonly detail: string;
}
/** A PDF's turn-end context: the fields the receipts name, the page history, and what the results disclosed. */
export interface PdfCheckContext {
  readonly limits: OpenLimits;
  readonly declared: readonly { readonly anchor: AnchorId; readonly shown: string }[];
  readonly history: readonly PageMoves[];
  /** Fields a result listed as not computed, which the claim must list in unverified. */
  readonly notComputed: readonly AnchorId[];
  /** Redaction marks still waiting for a person's review. */
  readonly marksWaiting: number;
}
export interface PdfFormatRow {
  readonly effect: PdfEffect;
  readonly diff: PdfEffectDiff;
  readonly applied: PdfApplied;
  readonly note: PdfNote;
  readonly card: PdfCard;
  readonly entry: PdfProposalEntry;
  readonly checks: PdfCheckContext;
}
