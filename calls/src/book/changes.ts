// What a save changed: the changes that `compare` finds between the file given and the one given back, each with the edit
// that asked for it, and why a formula of it has no value.
import type { SheetEdit } from "@agentic-office/service/ao/xlsx";
import { diffBooks } from "@agentic-office/service/core/book-pairs";
import { movedOf, toldOf } from "../book-pairs/changes.ts";
import type { Habits } from "@agentic-office/service/core/sml";
import type { Reason } from "../types.ts";
import { addressOf } from "./address.ts";
import { Asked, pairsOf } from "./asked.ts";
import type { InMemory } from "./session.ts";
import type { BookChange, BookMoved } from "./types.ts";

export interface Compared {
  readonly before: InMemory;
  readonly after: InMemory;
  /** The edits the save wrote. */
  readonly written: readonly SheetEdit[];
  readonly editOf: (e: SheetEdit) => number | undefined;
  /** Those of the country whose Excel shows the cells. */
  readonly habits: Habits;
  /** Why a formula has no value in the file given back, by its cell there, "Hires!E7". */
  readonly empty: (cell: string) => Reason;
}

/** `did`: the edits that a change is of, alone or with others. */
export function changesOf(x: Compared): { readonly changes: BookChange[]; readonly moved: BookMoved[]; readonly did: ReadonlySet<number> } {
  const [before, after] = [x.before.book.model, x.after.book.model];
  const pairs = pairsOf(before.sheets, after.sheets, x.written);
  // Of two rows alike only the save knows which one it took out. A list it sorted is told by what stands in it.
  const sorted = new Set(x.written.flatMap((e) => (e.kind === "sort" ? [e.sheet] : [])));
  const d = diffBooks(before, after, (old, now) => pairs.find((p) => p.was === old && p.now === now && !sorted.has(old.name) && !sorted.has(now.name))?.moves.known ?? null);
  const asked = new Asked(x.written, x.editOf, pairs, (now) => d.sheetsKept.find((s) => s.now === now)?.map);
  const changes = toldOf(d, x.habits).map(({ item, change }): BookChange => {
    const { followed: _, empty: __, ...c } = change;
    const edit = asked.edit(item, change);
    const none = c.part === "cells" ? c.holds.find((h) => h.formula !== null && h.value === null) : undefined;
    return { ...c, ...(none === undefined ? {} : { empty: x.empty(addressOf(none.sheet, none.cell)) }), ...(edit === undefined ? { followed: true as const } : { edit }) };
  });
  return { changes, moved: movedOf(d), did: asked.did };
}
