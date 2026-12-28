// What a save changed: the changes that `compare` finds between the file given and the one given back, each with the edit
// that asked for it, and why a formula of it has no value.
import type { SheetEdit } from "@agentic-office/service/ao/xlsx";
import { diffBooks } from "@agentic-office/service/core/book-pairs";
import { movedOf, toldOf } from "../book-pairs/changes.ts";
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
  /** Why a formula has no value in the file given back, by its cell there, "Hires!E7". */
  readonly empty: ReadonlyMap<string, Reason>;
}

/** `did`: the edits that a change is of, alone or with others. */
export function changesOf(x: Compared): { readonly changes: BookChange[]; readonly moved: BookMoved[]; readonly did: ReadonlySet<number> } {
  const [before, after] = [x.before.book.model, x.after.book.model];
  const pairs = pairsOf(before.sheets, after.sheets, x.written);
  // Of two rows alike only the save knows which one it took out. A list it sorted is told by what stands in it.
  const sorted = new Set(x.written.flatMap((e) => (e.kind === "sort" ? [e.sheet] : [])));
  const d = diffBooks(before, after, (old, now) => pairs.find((p) => p.was === old && p.now === now && !sorted.has(old.name) && !sorted.has(now.name))?.moves.known ?? null);
  const asked = new Asked(x.written, x.editOf, pairs);
  const changes = toldOf(d).map(({ item, change }): BookChange => {
    const { followed: _, empty, ...c } = change;
    const edit = asked.edit(item, change);
    const why = c.sheet === null || c.cells === null ? undefined : x.empty.get(addressOf(c.sheet, c.cells));
    const none = c.part === "cells" && c.kind !== "removed" ? (why ?? empty) : undefined;
    return { ...c, ...(none === undefined ? {} : { empty: none }), ...(edit === undefined ? { followed: true as const } : { edit }) };
  });
  return { changes, moved: movedOf(d), did: asked.did };
}
