// The view of an open document, built once per document: a document is a value, and so is its view.
import type { OpenDocument } from "@agentic-office/contracts";
import type { StoryScope } from "@agentic-office/types";
import { readDocument, type WDoc } from "../wml/index.ts";
import { flattenStory } from "./flatten.ts";
import type { DocView, StoryView } from "./model.ts";

const views = new WeakMap<WDoc, DocView>();

export function viewOf(doc: OpenDocument): DocView {
  const wdoc = readDocument(doc);
  const hit = views.get(wdoc);
  if (hit !== undefined) return hit;
  const view: DocView = { wdoc, stories: wdoc.stories.map((s) => flattenStory(s, wdoc)) };
  views.set(wdoc, view);
  return view;
}

export function storyView(view: DocView, scope: StoryScope): StoryView | undefined {
  return view.stories.find((s) => s.scope === scope);
}
