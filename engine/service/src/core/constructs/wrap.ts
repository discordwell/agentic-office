// set_link and set_control resolved: wrap the words, give the link or control whose text they are a new target or
// tag, or unwrap it. Links and controls are declared writes, not revisions: a w:hyperlink cannot
// sit inside a w:ins, and a wrapper around words the base holds has no revision form (inference).
import type { ReceiptNote, RefusalReason } from "@agentic-office/contracts";
import type { LinkTarget, OpId, SetControl, SetLink } from "@agentic-office/types";
import { ownBy, refuse, found, type Context, type Found } from "../ops/targets.ts";
import type { ControlProps } from "../wml/index.ts";
import { edgesOf, rangeOf, wrapperOf, wrappersIn, type Edge } from "./edges.ts";
import { bookmarkNames, nearest } from "./bookmarks.ts";
import {
  linksOver,
  restOf,
  tagsAround,
  targetText,
  type LinkPiece,
  type LinkTag,
} from "./link-tags.ts";
import { issue, resolveWords, type Words } from "./words.ts";

export type WrapAction =
  | {
      readonly do: "wrap_link";
      readonly open: Edge;
      readonly close: Edge;
      readonly target: LinkTarget;
    }
  | {
      readonly do: "wrap_control";
      readonly open: Edge;
      readonly close: Edge;
      readonly tag: string;
      readonly title: string | null;
    }
  | {
      /** The words linked, or with null unlinked, whatever links `over` they stand in or hold (SetLink.split). */
      readonly do: "link_words";
      readonly open: LinkTag;
      readonly close: LinkTag;
      readonly target: LinkTarget | null;
      readonly over: readonly LinkPiece[];
    }
  | { readonly do: "retarget"; readonly link: LinkPiece; readonly target: LinkTarget }
  | { readonly do: "unlink"; readonly link: LinkPiece }
  | {
      readonly do: "retag";
      readonly el: number;
      readonly props: ControlProps;
      readonly tag: string;
      readonly title: string | null;
    }
  | { readonly do: "unwrap_control"; readonly el: number; readonly props: ControlProps };

export interface WrapPlan {
  readonly k: "wrap";
  readonly index: number;
  readonly op: OpId;
  readonly notes: readonly ReceiptNote[];
  readonly words: Words;
  readonly action: WrapAction;
  /** What the effect declares: the link's target or the control's tag, before and after; null where none. */
  readonly before: string | null;
  readonly after: string | null;
}

const LINK_PARENTS = new Set(["w:p", "w:sdtContent", "w:smartTag", "w:customXml", "w:fldSimple"]);

/** Why no link can lead to `target`, or null. */
export function targetProblem(c: Context, target: LinkTarget, path: string): RefusalReason | null {
  if ("url" in target) return null;
  const names = bookmarkNames(c.wdoc);
  if (names.includes(target.bookmark)) return null;
  return issue(
    `${path}.target.bookmark`,
    `the document has no bookmark named "${target.bookmark}"`,
    names.length === 0
      ? "a url: this document has no bookmarks"
      : "the name of one of its bookmarks",
    nearest(target.bookmark, names),
  );
}

/** A new link may not hold or sit in another link, nor sit inside a pending insertion, which holds no w:hyperlink. */
function linkPlaceProblem(w: Words, open: Edge, path: string): RefusalReason | null {
  const parent = w.n.name[open.parent] ?? "";
  if (parent === "w:ins")
    return issue(
      `${path}.expect`,
      "the words are inside your own pending insertion, and a link cannot sit inside one",
      "the link in the `links` of the op that inserts the words",
    );
  if (!LINK_PARENTS.has(parent))
    return issue(
      `${path}.expect`,
      "the words are inside a link already",
      "words outside every link",
    );
  const holds = wrappersIn(w.para.pieces).some((p) => {
    const r = p.k === "link" ? rangeOf(w, p) : null;
    return r !== null && r.from >= w.span.from && r.to <= w.span.to;
  });
  return holds
    ? issue(`${path}.expect`, "the words hold a whole link", "words that hold no link")
    : null;
}

/** The words linked or unlinked wherever they stand, once every stretch left to a link they are in can take its tags. */
function linkWords(
  c: Context,
  target: LinkTarget | null,
  w: Words,
  over: readonly LinkPiece[],
  path: string,
): Found<WrapAction & { before: string | null }> {
  const own = ownBy(c.stamp);
  const tags = tagsAround(w, w.span, over, own, path);
  if (!("open" in tags)) return refuse(tags);
  for (const link of over) {
    const whole = rangeOf(w, link);
    for (const rest of whole === null ? [] : restOf(whole, [w.span])) {
      const kept = tagsAround(w, rest, over, own, path);
      if (!("open" in kept)) return refuse(kept);
    }
  }
  return found({ do: "link_words", ...tags, target, over, before: over[0]?.target ?? null });
}

function resolveLink(
  c: Context,
  op: SetLink,
  w: Words,
  index: number,
): Found<WrapAction & { before: string | null }> {
  const path = `ops[${index}]`;
  const existing = wrapperOf(w, "link");
  if (op.target !== null) {
    const bad = targetProblem(c, op.target, path);
    if (bad !== null) return refuse(bad);
  }
  if (existing?.k === "link") {
    if (op.target === null) return found({ do: "unlink", link: existing, before: existing.target });
    if (existing.target === targetText(op.target))
      return refuse({ code: "no_change", index, why: "same_text" });
    return found({ do: "retarget", link: existing, target: op.target, before: existing.target });
  }
  const over = op.split === true ? linksOver(w) : [];
  if (op.split === true && (op.target !== null || over.length > 0))
    return linkWords(c, op.target, w, over, path);
  if (op.target === null)
    return refuse(
      issue(
        `${path}.expect`,
        "the words are not the text of a link",
        "the whole text of the link to remove",
      ),
    );
  const edges = edgesOf({ words: w, own: ownBy(c.stamp), path });
  if (!("open" in edges)) return refuse(edges);
  const place = linkPlaceProblem(w, edges.open, path);
  if (place !== null) return refuse(place);
  return found({ do: "wrap_link", ...edges, target: op.target, before: null });
}

function resolveControl(
  c: Context,
  op: SetControl,
  w: Words,
  index: number,
): Found<WrapAction & { before: string | null }> {
  const path = `ops[${index}]`;
  const existing = wrapperOf(w, "control");
  if (existing?.k === "control") {
    const props = existing.props;
    // Word's lock against deletion blocks Remove Content Control only; its Properties still retag it.
    if (op.control === null && (props.lock === "sdt" || props.lock === "both"))
      return refuse({ code: "protected_part", anchor: w.target.anchor, part: "locked_control" });
    if (op.control === null)
      return found({ do: "unwrap_control", el: existing.at, props, before: props.tag ?? "" });
    const title = op.control.title ?? props.title;
    if (props.tag === op.control.tag && title === props.title)
      return refuse({ code: "no_change", index, why: "same_text" });
    return found({
      do: "retag",
      el: existing.at,
      props,
      tag: op.control.tag,
      title,
      before: props.tag ?? "",
    });
  }
  if (op.control === null)
    return refuse(
      issue(
        `${path}.expect`,
        "the words are not a content control",
        'the control\'s ⟦control "…"⟧ token, copied from a read',
      ),
    );
  const edges = edgesOf({ words: w, own: ownBy(c.stamp), path });
  if (!("open" in edges)) return refuse(edges);
  return found({
    do: "wrap_control",
    ...edges,
    tag: op.control.tag,
    title: op.control.title ?? null,
    before: null,
  });
}

export function resolveWrap(
  c: Context,
  op: SetLink | SetControl,
  index: number,
  id: OpId,
): Found<WrapPlan> {
  const path = `ops[${index}]`;
  const words = resolveWords(c, op, index, path);
  if (!words.ok) return words;
  const w = words.value;
  const r = op.op === "set_link" ? resolveLink(c, op, w, index) : resolveControl(c, op, w, index);
  if (!r.ok) return r;
  const { before, ...action } = r.value;
  const after =
    op.op === "set_link"
      ? op.target === null
        ? null
        : targetText(op.target)
      : op.control === null
        ? null
        : op.control.tag;
  return found({ k: "wrap", index, op: id, notes: w.notes, words: w, action, before, after });
}
