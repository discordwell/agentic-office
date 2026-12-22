// What the diff gathers as it walks: changes keyed by where they stand, so the result lists them in the folder's
// order with a deletion after the line before it; the problems and the notes.
import type {
  FolderChange,
  FolderNote,
  FolderProblem,
  LineAt,
} from "@agentic-office/contracts/folder";
import type { AnchorId, DocOp } from "@agentic-office/types";
import type { TableKeep } from "./table-keep.ts";

/**
 * Where an agent's cell paragraph goes: the base paragraph it pairs with, or the operations of the insert that makes
 * it, which name it `self`.
 */
export type CellPart =
  | { readonly anchor: AnchorId }
  | { readonly formats: DocOp[]; readonly self: AnchorId };

/** A change with where it stands and its number among those gathered. */
interface Placed {
  readonly key: number;
  readonly n: number;
  readonly change: FolderChange;
}
const inOrder = (changes: readonly Placed[]): FolderChange[] =>
  [...changes].sort((a, b) => a.key - b.key || a.n - b.n).map((c) => c.change);

export class Collect {
  readonly problems: FolderProblem[] = [];
  readonly notes: FolderNote[] = [];
  /** A problem told on a base line, by the block it names: its place is that block's (places.ts). */
  readonly pinned: Map<FolderProblem, AnchorId> = new Map();
  /** Lines saved together or not at all, as a replaced table's: one place each. */
  readonly joined: (readonly LineAt[])[] = [];
  /** Refused lines that no line around them waits for, as an empty one (places.ts apart). */
  readonly alone: LineAt[] = [];
  /** The tables a save replaces, and their rows: no other change of this save goes on them. */
  readonly replaced: Set<AnchorId> = new Set();
  /** Each changed row line's cell paragraphs as cells.ts paired them, by "file:line" (attach.ts newComment). */
  readonly cellParts: Map<string, readonly (readonly (CellPart | null)[])[]> = new Map();
  /** The engine's keeps of the tables the save changes, apart from the changes (table-keep.ts). */
  readonly keeps: TableKeep[] = [];
  /** Paragraphs new cells copy, moved there: deleted after the copies (cut.ts "away"). */
  readonly copied: Set<AnchorId> = new Set();
  /** Each paragraph moved into a cell, and its row's line: saved together or not at all. */
  readonly follows: [AnchorId, LineAt][] = [];
  private readonly changes: Placed[] = [];
  private readonly files: readonly string[];

  constructor(files: readonly string[]) {
    this.files = files;
  }

  /** Where a line stands: its file's place, then its line; `half` puts a deletion after the line it follows. */
  key(at: LineAt | null, half = false): number {
    if (at === null) return half ? 0.5 : 0;
    const file = Math.max(0, this.files.indexOf(at.file));
    return file * 1_000_000 + at.line + (half ? 0.5 : 0);
  }

  change(key: number, change: FolderChange): void {
    this.changes.push({ key, n: this.changes.length, change });
  }

  /** How many changes so far. */
  get size(): number {
    return this.changes.length;
  }

  /** The changes made since there were `n`. */
  since(n: number): FolderChange[] {
    return this.changes.slice(n).map((c) => c.change);
  }

  /** The place of the first change from `from` up to `to`, or null when there is none. */
  firstBetween(from: number, to: number): number | null {
    let first: number | null = null;
    for (const { key } of this.changes)
      if (key >= from && key < to && (first ?? key) >= key) first = key;
    return first;
  }

  /** Whether a change so far names this block. */
  names(anchor: AnchorId): boolean {
    return this.changes.some(
      ({ change: c }) =>
        ("anchor" in c && c.anchor === anchor) || ("anchors" in c && c.anchors.includes(anchor)),
    );
  }

  /** `now` in the place of the change `was`, or no change there for null. */
  swap(was: FolderChange, now: FolderChange | null): void {
    const k = this.changes.findIndex((c) => c.change === was);
    const at = this.changes[k];
    if (at === undefined) return;
    if (now === null) this.changes.splice(k, 1);
    else this.changes[k] = { ...at, change: now };
  }

  /** Whether a change stands at this key. */
  has(key: number): boolean {
    return this.changes.some((c) => c.key === key);
  }

  /** The changes as gathered, in the folder's order. */
  listed(): FolderChange[] {
    return inOrder(this.changes);
  }

  /** `more`: changes beside those gathered; `now`: gathered changes with what each is in this result. */
  result(
    more: readonly Extract<FolderChange, { readonly at: LineAt }>[] = [],
    now: ReadonlyMap<FolderChange, FolderChange> = new Map(),
  ): {
    readonly changes: readonly FolderChange[];
    readonly problems: readonly FolderProblem[];
    readonly notes: readonly FolderNote[];
  } {
    const own = this.changes.map((c) => ({ ...c, change: now.get(c.change) ?? c.change }));
    const beside = more.map((c, i) => ({ key: this.key(c.at), n: own.length + i, change: c }));
    const changes = inOrder([...own, ...beside]).map((c) => {
      // A new cell paragraph's operations that no comment filled are none (CellPart).
      if (c.c !== "inserted" || c.formats?.length !== 0) return c;
      const { formats: _none, ...rest } = c;
      return rest;
    });
    return { changes, problems: this.problems, notes: this.notes };
  }
}
