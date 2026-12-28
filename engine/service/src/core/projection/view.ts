// The view of an open document, built once per document: a document is a value, and so is its view.
import type { OpenDocument } from "@agentic-office/contracts";
import { atOnce, type Steps } from "@agentic-office/contracts/turns";
import type { StoryScope } from "@agentic-office/types";
import { documentSteps, readDocument, type WDoc } from "../wml/index.ts";
import { flatSteps } from "./flatten.ts";
import type { DocView, StoryView } from "./model.ts";

const views = new WeakMap<WDoc, DocView>();

export const viewOf = (doc: OpenDocument): DocView => views.get(readDocument(doc)) ?? atOnce(viewSteps(doc));

/** As viewOf, in steps. */
export function* viewSteps(doc: OpenDocument): Steps<DocView> {
  const wdoc = yield* documentSteps(doc);
  const hit = views.get(wdoc);
  if (hit !== undefined) return hit;
  const stories: StoryView[] = [];
  for (const s of wdoc.stories) stories.push(yield* flatSteps(s, wdoc));
  const made = views.get(wdoc);
  if (made !== undefined) return made;
  const view: DocView = { wdoc, stories };
  views.set(wdoc, view);
  return view;
}

export function storyView(view: DocView, scope: StoryScope): StoryView | undefined {
  return view.stories.find((s) => s.scope === scope);
}
