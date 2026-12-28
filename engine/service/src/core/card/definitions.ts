// The list and style definitions a turn added, which Word records no revision for: each new w:num and each new
// style, listed once under the first block that uses it, for the card's notTracked.
import type { ChangeCard, DocState } from "@agentic-office/contracts";
import { AnchorMapMismatch, bindAnchors } from "../anchors/bind.ts";
import { viewOf } from "../projection/view.ts";
import { attr, readDocument } from "../wml/index.ts";

/** The styles Word writes with every comment, a person's too, with no revision: no change the reader reviews. */
const COMMENT_STYLES: ReadonlySet<string> = new Set(["annotation text", "annotation reference"]);

export function definitionsAdded(
  base: DocState,
  draft: DocState,
): ChangeCard["notTracked"][number][] {
  const was = readDocument(base.doc);
  let bound;
  try {
    bound = bindAnchors(viewOf(draft.doc), draft.anchors);
  } catch (error) {
    if (error instanceof AnchorMapMismatch) return [];
    throw error;
  }
  const now = bound.view.wdoc;
  const lists = new Set([...now.numbering.nums.keys()].filter((id) => !was.numbering.nums.has(id)));
  const styles = new Set(
    [...now.sheet.byId.entries()]
      .filter(
        ([id, st]) => !was.sheet.byId.has(id) && !COMMENT_STYLES.has(st.name?.toLowerCase() ?? ""),
      )
      .map(([id]) => id),
  );
  const out: ChangeCard["notTracked"][number][] = [];
  if (lists.size === 0 && styles.size === 0) return out;
  const listed = new Set<string>();
  for (const s of bound.stories) {
    const n = now.stories.find((x) => x.part === s.story.part)?.named;
    s.story.blocks.forEach((b, i) => {
      const anchor = s.anchors[i];
      if (anchor === undefined || b.source.k !== "p" || n === undefined) return;
      const list = b.body.k === "text" ? b.body.list : null;
      if (list !== null && lists.has(list.listId) && !listed.has(`list ${list.listId}`)) {
        listed.add(`list ${list.listId}`);
        out.push({ anchor, what: "list" });
      }
      const p = b.source.para.at;
      for (let el = p; el <= (n.t.pair[p] ?? p); el++) {
        if (n.name[el] !== "w:pStyle" && n.name[el] !== "w:rStyle") continue;
        const id = attr(n, el, "w", "val") ?? "";
        if (!styles.has(id) || listed.has(`style ${id}`)) continue;
        listed.add(`style ${id}`);
        out.push({ anchor, what: "style" });
      }
    });
  }
  return out;
}
