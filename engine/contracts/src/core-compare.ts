// The core's compare and redline types. core/compare's two entry points take and return these.
import type {
  AnchorId,
  AnchorMap,
  RevisionKey,
  StoryScope,
  TurnStamp,
} from "@agentic-office/types";
import type { ChangeList, SideName, Unwritable } from "./compare.ts";
import type { DocState, OpenDocument, PackageRefusal } from "./core.ts";
import type { PendingChange } from "./pending.ts";
import type { RevisionShape } from "./revisions.ts";

/** A version to compare: its package, and its anchors when it has a map. */
export interface CompareSide {
  readonly doc: OpenDocument;
  readonly anchors: AnchorMap | null;
}

/** Why a compare or a redline gives no result. Typed, never a partial list. */
export type CompareRefusal =
  | { readonly code: "package_refused"; readonly side: SideName; readonly refusal: PackageRefusal }
  | {
      readonly code: "unsafe_revision_shape";
      readonly side: SideName;
      readonly scope: StoryScope;
      readonly anchor: AnchorId | null;
      readonly shape: RevisionShape;
      readonly detail: string;
    }
  | {
      readonly code: "overlaps_foreign_revision";
      readonly anchor: AnchorId;
      readonly revision: PendingChange;
    }
  | { readonly code: "core_fault"; readonly id: string };

export type CompareOutcome =
  | { readonly ok: true; readonly list: ChangeList }
  | { readonly ok: false; readonly refusal: CompareRefusal };

/** `a`'s package with each difference to `b` written as tracked revisions under one stamp. */
export interface Redline {
  readonly state: DocState;
  readonly list: ChangeList;
  /** The revisions it wrote. Revisions already in `a` are not among them. */
  readonly revisions: readonly RevisionKey[];
  /** What it did not write: the list's unwritable differences. */
  readonly notWritten: readonly Unwritable[];
}
export type RedlineOutcome =
  | { readonly ok: true; readonly redline: Redline }
  | { readonly ok: false; readonly refusal: CompareRefusal };

/** core/compare's two entry points, as @agentic-office/service/core exports them. */
export type CompareDocs = (a: CompareSide, b: CompareSide) => CompareOutcome;
export type RedlineDocs = (a: DocState, b: CompareSide, stamp: TurnStamp) => RedlineOutcome;
