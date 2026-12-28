// The view of an open document, built once per document: a document is a value, and so is its view.
import type { OpenDocument } from "@agentic-office/contracts";
import { atOnce, type Steps } from "@agentic-office/contracts/turns";
import type { StoryScope } from "@agentic-office/types";
import { documentSteps, readApart, readDocument, type WDoc } from "../wml/index.ts";
import { flatSteps } from "./flatten.ts";
import type { DocView, StoryView, ViewBlock, ViewBody } from "./model.ts";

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

/**
 * `doc` as a document that shows some of its blocks alone, each as it is among all of them: with its number, its heading and
 * the names of its notes. `isShown` tells a block that is asked for; what stands with it in one table or paragraph comes too.
 */
export function showingOnly(doc: OpenDocument, isShown: (b: ViewBlock) => boolean): OpenDocument {
  const own = readApart(doc);
  const stories = viewOf(doc).stories.map((s): StoryView => ({ ...s, blocks: blocksShown(s.blocks, isShown) }));
  views.set(readDocument(own), { wdoc: readDocument(own), stories });
  return own;
}

function blocksShown(blocks: readonly ViewBlock[], isShown: (b: ViewBlock) => boolean): ViewBlock[] {
  const out: ViewBlock[] = [];
  for (let from = 0, to = 0; from < blocks.length; from = to) {
    while (to < blocks.length && blocks[to]?.path[0] === blocks[from]?.path[0]) to++;
    const some = blocks.slice(from, to);
    if (!some.some(isShown)) continue;
    const less = from - out.length;
    for (const b of some) out.push(less === 0 ? b : { ...b, body: atOther(b.body, less) });
  }
  return out;
}

/** A body whose table and cells stand so many places further on in their story's blocks. */
function atOther(body: ViewBody, less: number): ViewBody {
  const at = (k: number): number => k - less;
  switch (body.k) {
    case "text":
      return body.cell === null ? body : { ...body, cell: { ...body.cell, table: at(body.cell.table) } };
    case "row":
      return { ...body, table: at(body.table), cells: body.cells.map((c) => c.map(at)), grid: body.grid.map(at) };
    case "cell":
      return { ...body, table: at(body.table), continues: body.continues === null ? null : at(body.continues) };
    default:
      return body;
  }
}

export function storyView(view: DocView, scope: StoryScope): StoryView | undefined {
  return view.stories.find((s) => s.scope === scope);
}
