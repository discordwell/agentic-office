// The bookmarks of a paragraph a tracked move took away, which stay in the old place and go with it as the move is
// accepted (revisions/write/moves.ts): each that something leads to gets a copy on the words in the new place, under a
// name of its own, since a file holds a name once. What led to the old one is led to the copy as a tracked change
// (ref-written.ts), so accepted or rejected it leads to the paragraph where it then stands.
import type { DocState } from "@agentic-office/contracts";
import { ownStamp, type PartName, type TurnStamp } from "@agentic-office/types";
import { revisionsOf } from "../revisions/registry/index.ts";
import { copiedMarks, type MoveHalf, type RevisionIds } from "../revisions/write/index.ts";
import { wAt } from "../revisions/write/xml.ts";
import { attr, type Named, type WDoc } from "../wml/index.ts";
import { namesLedTo } from "./pointers.ts";
import type { XmlSplice } from "../xml/index.ts";

export interface MarkCopies {
  readonly part: PartName | null;
  readonly splices: readonly XmlSplice[];
  /** The copy's name by the bookmark's. */
  readonly names: ReadonlyMap<string, string>;
}

export const NO_COPIES: MarkCopies = { part: null, splices: [], names: new Map() };
/** The most letters of a bookmark's name (Word). */
const LONGEST = 40;

/** The next name after `name` that no bookmark has: its number counted on, else 2 after it. */
function nextName(name: string, used: ReadonlySet<string>): string {
  const digits = /\d*$/u.exec(name)?.[0] ?? "";
  const stem = name.slice(0, name.length - digits.length);
  for (let k = digits === "" ? 2n : BigInt(digits) + 1n; ; k++) {
    const number = `${k}`.padStart(digits.length, "0");
    const next = `${stem.slice(0, LONGEST - number.length)}${number}`;
    if (!used.has(next.toLowerCase())) return next;
  }
}

/** The two halves of each move of the turn's own in the part, a paragraph of the one by its paragraph of the other. */
function ownMoves(state: DocState, part: PartName, stamp: TurnStamp): [MoveHalf, MoveHalf][] {
  return revisionsOf(state.doc).entries.flatMap((e) => {
    if (e.kind !== "move" || e.part !== part || !ownStamp(stamp, e.author, e.date)) return [];
    const side = (name: string): MoveHalf[] => {
      const by = new Map<number, Set<number>>();
      for (const f of e.elements)
        if (f.name === name && f.placement.k === "run")
          by.set(f.para, (by.get(f.para) ?? new Set()).add(f.el));
      return [...by].sort(([a], [b]) => a - b).map(([p, halves]) => ({ p, halves }));
    };
    const [from, to] = [side("w:moveFrom"), side("w:moveTo")];
    return from.length === to.length
      ? from.map((f, k): [MoveHalf, MoveHalf] => [f, to[k] ?? f])
      : [];
  });
}

/** The names of the bookmarks that start in paragraph `p`, or in the whole part. */
function namesIn(n: Named, p: number | null): string[] {
  const out: string[] = [];
  const end = p === null ? n.t.count : (n.t.pair[p] ?? p);
  for (let i = p ?? 0; i < end; i++)
    if (n.name[i] === "w:bookmarkStart") out.push(attr(n, i, "w", "name") ?? "");
  return out;
}

/** The copies the paragraphs of the turn's own moves take in their new places; none where one holds a bookmark there. */
export function markCopies(
  state: DocState,
  wdoc: WDoc,
  ids: RevisionIds,
  stamp: TurnStamp,
): MarkCopies {
  const story = wdoc.stories.find((s) => s.scope === "body");
  if (story === undefined) return NO_COPIES;
  const n = story.named;
  const moves = ownMoves(state, story.part, stamp).filter(
    ([from, to]) => namesIn(n, from.p).length > 0 && namesIn(n, to.p).length === 0,
  );
  if (moves.length === 0) return NO_COPIES;
  const led = namesLedTo(wdoc).all;
  const used = new Set(namesIn(n, null).map((x) => x.toLowerCase()));
  const names = new Map<string, string>();
  const made = new Map<string, string>();
  const splices = moves.flatMap(([from, to]) =>
    copiedMarks(n, from, to, (el) => {
      const [w, id] = [wAt(n.t, el), attr(n, el, "w", "id") ?? ""];
      const name = attr(n, el, "w", "name");
      if (name === undefined) {
        const own = made.get(id);
        return own === undefined ? "" : `<${w.el("bookmarkEnd")}${w.attrs({ id: own })}/>`;
      }
      if (!led.has(name)) return "";
      const next = nextName(name, used);
      const own = `${ids.unrecorded()}`;
      used.add(next.toLowerCase());
      names.set(name, next);
      made.set(id, own);
      return `<${w.el("bookmarkStart")}${w.attrs({ id: own, name: next })}/>`;
    }),
  );
  return { part: story.part, splices: splices.filter((s) => s.text !== ""), names };
}
