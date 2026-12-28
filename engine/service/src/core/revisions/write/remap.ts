// A review's anchors: a block keeps its anchor while its element survives, by its order among elements of its name; a
// block that reappears, a rejected deletion, gets a new one, and a block that goes retires its anchor.
import type { DocState, OpenDocument } from "@agentic-office/contracts";
import type {
  AnchorEntry,
  AnchorId,
  AnchorMap,
  DraftRev,
  OpId,
  PartName,
  ProposalId,
} from "@agentic-office/types";
import { bindAnchors } from "../../anchors/bind.ts";
import { issuedBy, mintForOp } from "../../anchors/mint.ts";
import { partAt } from "../../kept.ts";
import type { DocView, ViewBlock } from "../../projection/model.ts";
import { viewOf } from "../../projection/view.ts";
import { placesOf, type Named } from "../../wml/index.ts";
import { sourceToken } from "../registry/blocks.ts";
import { IDENTITY_NAMES, nthOf, type Survivors } from "./survivors.ts";

/** The source of a view block as (element name, token index, what of it the block shows). */
function identity(b: ViewBlock): readonly [string, number, string] {
  const s = b.source;
  switch (s.k) {
    case "p":
      return ["w:p", s.para.at, "p"];
    case "object":
      return ["w:p", s.para.at, `u${b.path.at(-1) ?? 0}`];
    case "sect":
      return ["w:p", s.para.at, "s"];
    case "tbl":
      return ["w:tbl", s.table.at, "t"];
    case "row":
      return s.cell === undefined ? ["w:tr", s.row.at, "r"] : ["w:tc", s.cell.at, "c"];
    case "sdt":
      return ["w:sdt", s.sdt.at, "d"];
  }
}

/**
 * Each block's key: its story's part, and its element's old ordinal through `old`, which maps a current ordinal back.
 * Not the story's scope: a section break the review takes away takes its header's story, and later ones count anew.
 */
function keys(
  view: DocView,
  old: (part: PartName, name: string, ordinal: number) => number | undefined,
): string[][] {
  return view.stories.map((story, k) => {
    const n = view.wdoc.stories[k]?.named;
    return story.blocks.map((b) => {
      const [name, token, what] = identity(b);
      if (n === undefined) return "";
      return `${story.part}|${name}|${old(story.part, name, nthOf(n, name, token)) ?? -1}|${what}`;
    });
  });
}

/** The elements a block can show that stand elsewhere among the tokens than the ones they were of. */
const strays = (was: Named, now: Named, left: Survivors | undefined): ReadonlySet<number> =>
  new Set(
    IDENTITY_NAMES.flatMap((name) => {
      const [before, after] = [placesOf(was, name), placesOf(now, name)];
      if (left?.all(name) !== false && (before === after || partAt(after, before) === after.length)) return [];
      return after.filter((el, nth) => before[left?.old(name, nth) ?? nth] !== el);
    }),
  );

/** Whether each block stands where it did and is of the element it was of, as after a decision that takes out no block. */
function unmoved(before: DocView, after: DocView, survivors: ReadonlyMap<PartName, Survivors>, map: AnchorMap): boolean {
  let blocks = 0;
  const same = before.stories.every((was, k) => {
    const now = after.stories[k];
    const [m, n] = [before.wdoc.stories[k]?.named, after.wdoc.stories[k]?.named];
    if (now === undefined || m === undefined || n === undefined || now.part !== was.part || now.scope !== was.scope || now.blocks.length !== was.blocks.length) return false;
    blocks += was.blocks.length;
    const left = survivors.get(was.part);
    const strayed = strays(m, n, left);
    if (strayed.size === 0 && partAt(was.blocks, now.blocks) === was.blocks.length) return true;
    return was.blocks.every((b, i) => {
      const c = now.blocks[i];
      if (b === c && (strayed.size === 0 || !strayed.has(sourceToken(b.source)))) return true;
      if (c === undefined || b.path.length !== c.path.length || !b.path.every((x, p) => x === c.path[p])) return false;
      const [[name, el, what], [name2, el2, what2]] = [identity(b), identity(c)];
      const nth = nthOf(n, name2, el2);
      return name === name2 && what === what2 && nthOf(m, name, el) === (left?.old(name2, nth) ?? nth);
    });
  });
  return same && before.stories.length === after.stories.length && blocks === map.entries.length;
}

export function remap(
  state: DocState,
  doc: OpenDocument,
  survivors: ReadonlyMap<PartName, Survivors>,
  label: string,
): AnchorMap {
  const before = bindAnchors(viewOf(state.doc), state.anchors);
  if (unmoved(before.view, viewOf(doc), survivors, state.anchors)) return state.anchors;
  const oldKeys = keys(before.view, (_p, _n, o) => o);
  const byKey = new Map<string, AnchorId>();
  before.stories.forEach((s, k) =>
    s.anchors.forEach((a, i) => byKey.set(oldKeys[k]?.[i] ?? "", a)),
  );
  const after = viewOf(doc);
  const newKeys = keys(after, (part, name, o) => survivors.get(part)?.old(name, o) ?? o);
  const issued = issuedBy(state.anchors);
  const used = new Set<AnchorId>();
  const entries: AnchorEntry[] = [];
  let minted = 0;
  after.stories.forEach((story, k) =>
    story.blocks.forEach((b, i) => {
      let anchor = byKey.get(newKeys[k]?.[i] ?? "");
      if (anchor === undefined || used.has(anchor)) {
        anchor = mintForOp(label as ProposalId, 0 as OpId, minted++, issued);
        issued.add(anchor);
      }
      used.add(anchor);
      entries.push({ anchor, scope: b.scope, path: b.path, kind: b.kind });
    }),
  );
  const gone = state.anchors.entries.filter((e) => !used.has(e.anchor));
  const had = new Map(state.anchors.entries.map((e) => [e.anchor, e]));
  const same =
    minted === 0 &&
    gone.length === 0 &&
    entries.every((e) => {
      const was = had.get(e.anchor);
      return was !== undefined && was.scope === e.scope && was.path.join(".") === e.path.join(".");
    });
  if (same) return state.anchors;
  // A decision is no operation of its own, so a block it took is retired by none (op ids start at 1: a stored 0 was
  // refused on reading back, and ao could open the folder no more after an accepted paragraph mark).
  const retired = gone.map((e) => ({ anchor: e.anchor, byOp: null, inDraft: 0 as DraftRev }));
  return { entries, retired: [...state.anchors.retired, ...retired] };
}
