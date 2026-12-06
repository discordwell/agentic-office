// An insert's new blocks as doc.read with grid projects them: its receipt prints each one beside its anchor, and a
// new table as its rows and cells, so the model sees where every block landed. A new list item's next item,
// renumbered, is a note, so the model need not read again to report it.
import type {
  AskedChange,
  DocState,
  ProjectedBlock,
  ReceiptNote,
  ViewContext,
} from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { bindAnchors, type BoundStory } from "../../core/anchors/index.ts";
import { showsMarks } from "../../core/marks/index.ts";
import { projectedBlock, viewOf, viewParts } from "../../core/projection/index.ts";

/** The blocks of `anchors` in reading order, as a window holds them: a cell is named by its row, not on its own. */
function projected(
  state: DocState,
  anchors: readonly string[],
  view: ViewContext,
): ProjectedBlock[] {
  const bound = bindAnchors(viewOf(state.doc), state.anchors);
  const wanted = new Set(anchors);
  const parts = viewParts(view);
  const marks = showsMarks(view);
  return bound.stories.flatMap((s) =>
    s.story.blocks.flatMap((b, i) =>
      b.kind !== "cell" && wanted.has(s.anchors[i] ?? "")
        ? [projectedBlock(s, i, bound.view.wdoc, view.viewer, parts, marks)]
        : [],
    ),
  );
}

/** Each insert of `asked` with its new blocks as the draft after it shows them. */
export function withNewBlocks(
  asked: readonly AskedChange[],
  state: DocState,
  view: ViewContext,
): AskedChange[] {
  return asked.map((x) =>
    x.kind === "insert_blocks" ? { ...x, blocks: projected(state, x.anchors, view) } : x,
  );
}

const listAt = (s: BoundStory | undefined, i: number) => {
  const body = s?.story.blocks[i]?.body;
  return body?.k === "text" ? body.list : null;
};

/** The next item, in its list and at its level, after each insert's last new block, when the insert changed its label. */
export function renumberedItems(
  asked: readonly AskedChange[],
  before: DocState,
  after: DocState,
): ReceiptNote[] {
  const was = bindAnchors(viewOf(before.doc), before.anchors);
  const now = bindAnchors(viewOf(after.doc), after.anchors);
  const labelWas = (a: AnchorId): string | null | undefined => {
    const at = was.at.get(a);
    return at === undefined ? undefined : (listAt(was.stories[at.story], at.block)?.label ?? null);
  };
  return asked.flatMap((x): ReceiptNote[] => {
    const last = x.kind === "insert_blocks" ? x.anchors.at(-1) : undefined;
    const at = last === undefined ? undefined : now.at.get(last);
    if (at === undefined) return [];
    const s = now.stories[at.story];
    const mine = listAt(s, at.block);
    if (s === undefined || mine === null) return [];
    for (let i = at.block + 1; i < s.anchors.length; i++) {
      const next = listAt(s, i);
      const anchor = s.anchors[i];
      if (next?.listId !== mine.listId || next.level !== mine.level || anchor === undefined)
        continue;
      const old = labelWas(anchor);
      return next.label === null || old === undefined || old === next.label
        ? []
        : [{ note: "item_renumbered", anchor, label: next.label }];
    }
    return [];
  });
}
