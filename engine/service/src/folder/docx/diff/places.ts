// Which changes a save keeps or holds together. A line that keeps its block is a place of its own. The new and
// deleted lines between two kept lines are one place, since they are written as one stretch: a table typed in place
// of tab lines, or a retyped paragraph. A moved line joins the place it left, so its deletion never saves without its
// insertion. A save applies a place whole or not at all.
import type { FolderChange, FolderProblem, LineAt } from "@agentic-office/contracts/folder";
import type { AnchorId } from "@agentic-office/types";
import type { BaseView } from "./base.ts";
import { deletedAlone } from "./deletions.ts";
import type { Seq } from "./seq.ts";

const lineKey = (at: LineAt): string => `${at.file}:${at.line}`;

/** A problem no line names stops the whole save. */
export const WHOLE = "*";

export class Places {
  private readonly parent = new Map<string, string>();
  private readonly ofLine = new Map<string, string>();
  private readonly ofAnchor = new Map<AnchorId, string>();
  /** The block each kept line holds, by "file:line". */
  private readonly keeps = new Map<string, AnchorId>();
  /** A problem told on a line of the base, not of the agent's files: the place of the block it names. */
  readonly pinned: Map<FolderProblem, AnchorId> = new Map();

  private find(x: string): string {
    let r = x;
    while (this.parent.has(r) && this.parent.get(r) !== r) r = this.parent.get(r) as string;
    return r;
  }

  private union(a: string, b: string): void {
    const [x, y] = [this.find(a), this.find(b)];
    if (x !== y) this.parent.set(y, x);
  }

  /** One sequence's places, after its anchors, spine and repairs are settled. */
  add(view: BaseView, seq: Seq): void {
    const g = seq.group;
    let gap = `${g}:G`;
    for (const e of seq.entries) {
      if (e.base !== null) {
        gap = `${g}:G${e.base.anchor}`;
        this.ofLine.set(lineKey(e.line.at), `${g}:L${e.base.anchor}`);
        this.keeps.set(lineKey(e.line.at), e.base.anchor);
        for (const cell of (e.base.cells ?? []).flat())
          this.ofAnchor.set(cell, `${g}:L${e.base.anchor}`);
      } else this.ofLine.set(lineKey(e.line.at), gap);
    }
    // A ↳ line goes with the line it hangs on.
    const order = (view.files.get(g) ?? []).map((f) => f.path);
    const rank = (at: LineAt): number => order.indexOf(at.file) * 1_000_000 + at.line;
    for (const a of seq.attach) {
      const above = seq.entries.filter((e) => rank(e.line.at) < rank(a.at)).at(-1);
      const place = above === undefined ? undefined : this.ofLine.get(lineKey(above.line.at));
      if (place !== undefined) this.ofLine.set(lineKey(a.at), place);
    }
    const kept = new Set(seq.entries.flatMap((e) => (e.base === null ? [] : [e.base.anchor])));
    let left = `${g}:G`;
    for (const b of view.groups.get(g) ?? []) {
      if (kept.has(b.anchor)) left = `${g}:G${b.anchor}`;
      else if (deletedAlone(b)) {
        // Deleted alone and refused (deletions.ts), it parts the deleted lines on either side.
        this.ofAnchor.set(b.anchor, `${g}:U${b.anchor}`);
        left = `${g}:G${b.anchor}`;
      } else if (!this.ofAnchor.has(b.anchor)) this.ofAnchor.set(b.anchor, left);
    }
    for (const e of seq.entries) {
      const from = e.line.anchor === "new" ? undefined : this.ofAnchor.get(e.line.anchor);
      const to = this.ofLine.get(lineKey(e.line.at));
      if (e.moved && from !== undefined && to !== undefined) this.union(from, to);
    }
  }

  /** A block moved into a cell saves with the row line it went to, or not at all. */
  follow(anchor: AnchorId, at: LineAt): void {
    const from = this.ofAnchor.get(anchor);
    if (from !== undefined) this.union(from, this.line(at));
  }

  /** These lines save together or not at all. */
  join(ats: readonly LineAt[]): void {
    const [first, ...rest] = ats;
    if (first === undefined) return;
    for (const at of rest) this.union(this.line(first), this.line(at));
  }

  private line(at: LineAt): string {
    return this.find(this.ofLine.get(lineKey(at)) ?? `?${lineKey(at)}`);
  }

  ofChange(c: FolderChange): string {
    if (c.c === "deleted") {
      const a = c.anchors[0];
      const at = this.ofAnchor.get(a as AnchorId);
      return at === undefined ? this.line(c.was[0] ?? { file: "", line: 0 }) : this.find(at);
    }
    if (c.c === "inserted") return this.line(c.at[0] ?? { file: "", line: 0 });
    return this.line(c.at);
  }

  /** The agent's lines in these places, as "file:line": what a save that holds them did not write. */
  linesIn(held: ReadonlySet<string>): Set<string> {
    return new Set(
      [...this.ofLine.keys()].filter((k) => held.has(this.find(this.ofLine.get(k) ?? ""))),
    );
  }

  /** The base's blocks in these places: a kept line's, a deleted or moved block's, and a held row's cells. */
  anchorsIn(held: ReadonlySet<string>): Set<AnchorId> {
    const lines = [...this.linesIn(held)].flatMap((k) => {
      const a = this.keeps.get(k);
      return a === undefined ? [] : [a];
    });
    const gone = [...this.ofAnchor].flatMap(([a, p]) => (held.has(this.find(p)) ? [a] : []));
    return new Set([...lines, ...gone]);
  }

  ofProblem(p: FolderProblem): string {
    const a = this.pinned.get(p);
    if (a !== undefined) return this.find(this.ofAnchor.get(a) ?? WHOLE);
    return p.at === null ? WHOLE : this.line(p.at);
  }
}
