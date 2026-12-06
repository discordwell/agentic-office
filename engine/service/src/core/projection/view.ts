// The view of an open document, built once per document: a document is a value, and so is its view.
import type { OpenDocument } from "@agentic-office/contracts";
import type { StoryScope } from "@agentic-office/types";
import { readDocument } from "../wml/index.ts";
import { flattenStory } from "./flatten.ts";
import type { DocView, StoryView } from "./model.ts";

const views = new WeakMap<OpenDocument, DocView>();

export function viewOf(doc: OpenDocument): DocView {
  const hit = views.get(doc);
  if (hit !== undefined) return hit;
  const wdoc = readDocument(doc);
  const view: DocView = { wdoc, stories: wdoc.stories.map((s) => flattenStory(s, wdoc)) };
  views.set(doc, view);
  return view;
}

export function storyView(view: DocView, scope: StoryScope): StoryView | undefined {
  return view.stories.find((s) => s.scope === scope);
}
