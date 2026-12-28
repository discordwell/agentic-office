// A line of the body moved whose paragraph holds a note, a picture or another object, which no new line can hold: in a
// direct save the paragraph itself goes to its place, with every edit of its line made in it where it stood
// (core/ops/paragraph-move.ts), as a table moved whole does (table-moved.ts). A floating object that stands on it, such
// as a text box, goes with it where the object's own line does, right under its paragraph's.
import type { AnchorId } from "@agentic-office/types";
import type { BaseView } from "./base.ts";
import { lineText } from "./line.ts";
import { isSectionLine } from "./sections.ts";
import type { Unmoved } from "./moved-pending.ts";
import type { Entry, Seq } from "./seq.ts";

/** The floating objects that stand on paragraph `a` (render/stands-on.ts). */
const standing = (view: BaseView, a: AnchorId): AnchorId[] =>
  [...(view.base.standsOn ?? [])].flatMap(([object, on]) => (on === a ? [object] : []));

/** Why a paragraph some floating object stands on cannot be written anew, or null where none does. */
export function stoodOn(view: BaseView, a: AnchorId): string | null {
  const [line] = standing(view, a).flatMap((object) => view.entries.get(object)?.line ?? []);
  if (line === undefined) return null;
  const words = lineText(line).replace(/^\{\w+\} /u, "").replace(/ · kept as is⟧$/u, "⟧");
  return `${words.length > 80 ? `${words.slice(0, 78)}…⟧` : words} stands on it and goes where it goes`;
}

/** The lines of the objects that stand on the paragraph of the line at `k`, where they are right under it; else null. */
export function underIt(view: BaseView, seq: Seq, k: number): readonly Entry[] | null {
  const a = seq.entries[k]?.base?.anchor;
  const objects = new Set(a === undefined ? [] : standing(view, a));
  const lines = seq.entries.slice(k + 1, k + 1 + objects.size);
  return lines.every((e) => e.base !== null && objects.has(e.base.anchor)) && lines.length === objects.size
    ? lines
    : null;
}

const canGo = (view: BaseView, e: Entry): boolean =>
  e.line.kind === "block" && e.base !== null && view.base.asItIs?.has(e.base.anchor) === true;

/**
 * The lines that go with the paragraph of the line at `k` as it stands, its own among them, or null where none can: it
 * goes in a direct save alone, to no place between two rows, and to none right above a section's end.
 */
export function asItStands(view: BaseView, seq: Seq, k: number): readonly Entry[] | null {
  const e = seq.entries[k];
  if (view.tracked === true || e === undefined || !canGo(view, e)) return null;
  const objects = underIt(view, seq, k);
  if (objects === null) return null;
  const [above, below] = [seq.entries[k - 1], seq.entries[k + 1 + objects.length]];
  if (above?.line.kind === "row" && below?.line.kind === "row") return null;
  return below !== undefined && isSectionLine(below.line) ? null : [e, ...objects];
}

/** Takes the paragraph of the line at `k` to where the line stands, with the objects on it, and says whether it does. */
export function goesAsIs(view: BaseView, seq: Seq, k: number): boolean {
  const all = asItStands(view, seq, k);
  for (const x of all ?? []) x.relocated = { after: null, before: null };
  return all !== null;
}

/** Why the line at `k` stays, `why` or an object left behind, and what takes it where it was put; null where no save does. */
export function wayThere(view: BaseView, seq: Seq, k: number, why: string): Unmoved | null {
  const e = seq.entries[k];
  if (e === undefined || e.base === null || !canGo(view, e)) return null;
  const left = underIt(view, seq, k) === null ? stoodOn(view, e.base.anchor) : null;
  if (left === null && view.tracked !== true) return null;
  const along = "that object's line right under this one";
  const or =
    view.tracked !== true
      ? `or move ${along} too`
      : `or save the move in a save without --track${left === null ? "" : `, ${along}`}`;
  return { why: left ?? why, or, instead: null };
}
