// What a save changed: the changes that `compare` finds between the file given and the one given back, each with the edit
// that asked for it, and why a formula of it has no value.
import type { SheetEdit } from "@agentic-office/service/ao/xlsx";
import { cellKey } from "@agentic-office/service/ao/xlsx";
import { diffBooks } from "@agentic-office/service/core/book-pairs";
import { isSeen, movedOf, toldOf } from "../book-pairs/changes.ts";
import { addressOf } from "../book-pairs/lines.ts";
import type { Habits } from "@agentic-office/service/core/sml";
import type { Reason } from "../types.ts";
import { withReason } from "./empty.ts";
import { Asked, pairsOf } from "./asked.ts";
import type { WithCuts } from "./cuts.ts";
import type { InMemory } from "./session.ts";
import type { BookChange, BookMoved } from "./types.ts";

export interface Compared {
  readonly before: InMemory;
  readonly after: InMemory;
  /** The edits the save wrote. */
  readonly written: readonly SheetEdit[];
  readonly editOf: (e: SheetEdit) => number | undefined;
  /** The cells that edits moved, and where they stand now. */
  readonly cuts: WithCuts["cuts"];
  /** The edits that gave names, by the names in small letters. */
  readonly named: ReadonlyMap<string, number>;
  /** Those of the country whose Excel shows the cells. */
  readonly habits: Habits;
  /** Why a formula has no value in the file given back, by its cell there, "Hires!E7". */
  readonly empty: (cell: string) => Reason;
}

/** `did`: the edits that a change is of, alone or with others; `together`: by the edit that a change names, all of them; `anew`: the formulas with another value that no change is behind, "Hires!E7". */
export function changesOf(x: Compared): { readonly changes: BookChange[]; readonly moved: BookMoved[]; readonly did: ReadonlySet<number>; readonly together: ReadonlyMap<number, ReadonlySet<number>>; readonly anew: readonly string[] } {
  const [before, after] = [x.before.book.model, x.after.book.model];
  const pairs = pairsOf(before.sheets, after.sheets, x.written);
  // Of two rows alike only the save knows which one it took out. A list it sorted is told by what stands in it.
  const sorted = new Set([...x.written.flatMap((e) => (e.kind === "sort" ? [e.sheet] : [])), ...x.cuts.flatMap(({ cut }) => before.sheets.flatMap((s) => (s.key === cut.sheet || s.key === cut.to ? [s.name] : [])))]);
  const d = diffBooks(before, after, (old, now) => pairs.find((p) => p.was === old && p.now === now && !sorted.has(old.name) && !sorted.has(now.name))?.moves.known ?? null);
  const asked = new Asked(x, pairs, (now) => d.sheetsKept.find((s) => s.now === now)?.map);
  const changes = toldOf(d, x.habits).filter((t) => isSeen(t.change)).map(({ item, change }): BookChange => {
    const { followed: _, empty: __, ...c } = change;
    const edit = asked.edit(item, change);
    return { ...withReason(c, x.empty), ...(edit === undefined ? { followed: true as const } : { edit }) };
  });
  const anew = d.unreasoned.flatMap(({ now, is }) => { const s = after.sheets.find((one) => one.key === now?.at.sheet); return s === undefined ? [] : [addressOf(s, cellKey(is.row, is.col))]; });
  return { changes, moved: movedOf(d), did: asked.did, together: asked.together, anew };
}
