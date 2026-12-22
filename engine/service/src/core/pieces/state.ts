// What the projection reads: a draft's package, its model and its anchors, and the arm and session facts the view
// names. The projection is a pure function of these.
import type {
  DeckViewSwitches,
  FontMetricsSource,
  OpenDocument,
  PersonChangeNote,
} from "@agentic-office/contracts";
import type { AnchorMap, DeckAnchorEntry, DraftRev, FileId } from "@agentic-office/types";
import type { renderDeckProjection } from "@agentic-office/contracts/deck-view";
import type { DeckModel } from "../pml/index.ts";

export interface DeckState {
  /** The package, for the relationships a link names. */
  readonly doc: OpenDocument;
  readonly deck: DeckModel;
  readonly anchors: AnchorMap<DeckAnchorEntry>;
}

export interface DeckViewContext {
  /** The file's name, as the session lists it. */
  readonly doc: string;
  readonly file: FileId;
  readonly draft: DraftRev;
  readonly switches: DeckViewSwitches;
  readonly fonts: FontMetricsSource;
  /** Every look flag, none dropped past LOOK_CAP (DocPolicy.everyLook). */
  readonly everyLook?: boolean;
  readonly changedSinceBase: readonly PersonChangeNote[];
  /** The session's other files, by name. */
  readonly attachments: readonly string[];
  /** The text the result may take, about 16,000 characters. */
  readonly budgetChars: number;
  /** The surface's call renderer, as the renderers take it. */
  readonly render: Parameters<typeof renderDeckProjection>[3];
}
