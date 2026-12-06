// What a search of the draft reads: the session hands these texts to the deps' regex runner, which runs the pattern
// in a short-lived worker, before the search itself runs the pattern on the host's thread. An edit by text looks
// for its closest miss in the same blocks (by-text.ts).
import type { DocState, TextBlock, ViewContext } from "@agentic-office/contracts";
import { bindAnchors } from "../../core/anchors/index.ts";
import { textBlockOf, viewOf, viewParts } from "../../core/projection/index.ts";

/** Every text block a search of the draft reads, in document order. */
export function searchedBlocks(state: DocState, view: ViewContext): TextBlock[] {
  const bound = bindAnchors(viewOf(state.doc), state.anchors);
  return bound.stories.flatMap((story) =>
    story.story.blocks.flatMap((b, i) =>
      b.body.k === "text"
        ? [textBlockOf(story, i, bound.view.wdoc, view.viewer, viewParts(view))]
        : [],
    ),
  );
}

/** Every block text a search of the draft reads. */
export function searchedTexts(state: DocState, view: ViewContext): string[] {
  return searchedBlocks(state, view).map((b) => b.text);
}
