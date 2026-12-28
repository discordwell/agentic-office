// The captions of files that run on in one another, as the parts of a report do: each counts on from those before it,
// and the references to it show the number that it has now.
import type { OpenDocument } from "@agentic-office/contracts";
import type { OpId } from "@agentic-office/types";
import { wordAnchors } from "../anchors/word-names.ts";
import { isInStep } from "../ops/captions.ts";
import { NO_EFFECT, withRefs } from "../ops/refs.ts";
import { viewOf } from "../projection/view.ts";
import { acceptRevisions } from "../revisions/write/index.ts";
import { idFloor } from "../revisions/write/ids.ts";

/** The code of a list of the captions of one label, \c, or \a. */
const LIST = /\bTOC\b[^<]*\\[ca]\b/iu;

/** Whose the numbers written would be: none is left tracked. */
const WRITTEN = { author: "ao", date: "2000-01-01T00:00:00Z" };

export interface CountedOn {
  readonly doc: OpenDocument;
  /** The captions of `series` that show the numbers of their own file still, as those in text boxes: Word counts them on when its fields are updated. */
  readonly left: readonly string[];
  /** Whether a list of captions, as of tables, shows the numbers that they had in it. */
  readonly listed: boolean;
}

/** `first`: the file that the others came after, whose captions show the numbers that they have. `series`: those that count on, each by its identifier. */
export function countedOn(first: OpenDocument, joined: OpenDocument, series: ReadonlyMap<string, string>): CountedOn {
  const state = (doc: OpenDocument) => ({ doc, anchors: wordAnchors(doc) });
  // The references show what the captions of their own file were, and the numbers were right in the first one alone.
  const whole = state(joined);
  const done = withRefs(whole, whole, { effect: NO_EFFECT, perOp: new Map() }, 1 as OpId, { mode: "direct", stamp: WRITTEN, floor: idFloor(joined) }, state(first));
  const doc = done === null ? joined : acceptRevisions(done.state, done.effect.revisions).doc;
  const now = state(doc);
  const listed = viewOf(doc).wdoc.stories.some((s) => s.scope === "body" && LIST.test(s.named.t.source));
  return { doc, listed, left: [...series].flatMap(([id, named]) => (isInStep(now, id) ? [] : [named])) };
}
