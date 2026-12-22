// Which changes a save keeps or holds together. A line that keeps its block is a place of its own. The new and
// deleted lines between two kept lines are one place, since they are written as one stretch: a table typed in place
// of tab lines, or a retyped paragraph. A moved line joins the place it left, so its deletion never saves without its
// insertion. A line the parser refused is the place of the blocks it names. A save applies a place whole or not at
// all.
import type { FolderChange, FolderProblem, LineAt } from "@agentic-office/contracts/folder";
import type { AnchorId } from "@agentic-office/types";
import type { BaseEntry, BaseView } from "./base.ts";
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

  /**
   * One sequence's places, after its anchors, spine and repairs are settled. `parsed`: the parser's problems, whose
   * lines are no entry of the sequence.
   */
  add(view: BaseView, seq: Seq, parsed: readonly FolderProblem[] = []): void {
    const g = seq.group;
    let gap = `${g}:G`;
    for (const e of seq.entries) {
      if (e.base !== null) {
        gap = `${g}:G${e.base.anchor}`;
        this.ofLine.set(lineKey(e.line.at), `${g}:L${e.base.anchor}`);
        this.keeps.set(lineKey(e.line.at), e.base.anchor);
        this.cellsOf(e.base, `${g}:L${e.base.anchor}`);
      } else this.ofLine.set(lineKey(e.line.at), gap);
    }
    // The body's last line is no entry: it holds the last section's page setup, and is a place of its own.
    if (seq.end !== undefined) this.ofLine.set(lineKey(seq.end.at), `${g}:E`);
    // A ↳ line goes with the line it hangs on. One the parser refused holds another line of the file (parse/joined.ts),
    // which the folder a save lays out would lose: it stops the whole save.
    const order = (view.files.get(g) ?? []).map((f) => f.path);
    const rank = (at: LineAt): number => order.indexOf(at.file) * 1_000_000 + at.line;
    for (const a of seq.attach) {
      if (seq.refusedAt.has(lineKey(a.at))) {
        this.ofLine.set(lineKey(a.at), WHOLE);
        continue;
      }
      const above = seq.entries.filter((e) => rank(e.line.at) < rank(a.at)).at(-1);
      const place = above === undefined ? undefined : this.ofLine.get(lineKey(above.line.at));
      if (place !== undefined) this.ofLine.set(lineKey(a.at), place);
    }
    const kept = new Set(seq.entries.flatMap((e) => (e.base === null ? [] : [e.base.anchor])));
    const named = this.unread(view, seq, parsed, kept, rank);
    let left = `${g}:G`;
    for (const b of view.groups.get(g) ?? []) {
      if (kept.has(b.anchor)) left = `${g}:G${b.anchor}`;
      else if (named.has(b.anchor)) this.cellsOf(b, this.ofAnchor.get(b.anchor) ?? left);
      else if (deletedAlone(b)) {
        // Deleted alone and refused (deletions.ts), it parts the deleted lines on either side.
        this.ofAnchor.set(b.anchor, `${g}:U${b.anchor}`);
        left = `${g}:G${b.anchor}`;
      } else {
        if (!this.ofAnchor.has(b.anchor)) this.ofAnchor.set(b.anchor, left);
        this.cellsOf(b, left);
      }
    }
    for (const e of seq.entries) {
      const from = e.line.anchor === "new" ? undefined : this.ofAnchor.get(e.line.anchor);
      const to = this.ofLine.get(lineKey(e.line.at));
      if (e.moved && from !== undefined && to !== undefined) this.union(from, to);
    }
  }

  /** A row's cell paragraphs are where the row is. */
  private cellsOf(b: BaseEntry, place: string): void {
    for (const cell of (b.cells ?? []).flat()) this.ofAnchor.set(cell, place);
  }

  /**
   * The parser's refused lines, which no entry stands for. One is the place of the blocks it names that no entry
   * keeps, so that holding it takes them out of the folder the save lays out and the line goes back in their stead;
   * one that names none goes with the new lines around it. The blocks they took.
   */
  private unread(
    view: BaseView,
    seq: Seq,
    parsed: readonly FolderProblem[],
    kept: ReadonlySet<AnchorId>,
    rank: (at: LineAt) => number,
  ): Set<AnchorId> {
    const g = seq.group;
    const taken = new Set<AnchorId>();
    for (const p of parsed) {
      const at = p.at;
      if (at === null || rank(at) < 0 || this.ofLine.has(lineKey(at))) continue;
      const names = [...(p.wrote ?? "").matchAll(/\{([0-9a-z]{6})\}/gu)].flatMap((m) => {
        const a = m[1] as AnchorId;
        return view.entries.get(a)?.group === g && !kept.has(a) ? [a] : [];
      });
      const above = seq.entries
        .filter((e) => e.base !== null && rank(e.line.at) < rank(at))
        .at(-1);
      const place =
        names[0] === undefined ? `${g}:G${above?.base?.anchor ?? ""}` : `${g}:L${names[0]}`;
      this.ofLine.set(lineKey(at), place);
      for (const a of names) {
        const was = this.ofAnchor.get(a);
        if (was === undefined) this.ofAnchor.set(a, place);
        else this.union(was, place);
        taken.add(a);
      }
    }
    return taken;
  }

  /**
   * A block moved into a cell saves with the row line it went to, or not at all; so does one a refused line names,
   * unless that line stops the whole save.
   */
  follow(anchor: AnchorId, at: LineAt): void {
    const from = this.ofAnchor.get(anchor);
    const to = this.line(at);
    if (from !== undefined && to !== WHOLE) this.union(from, to);
  }

  /** These lines save together or not at all. */
  join(ats: readonly LineAt[]): void {
    const [first, ...rest] = ats;
    if (first === undefined) return;
    for (const at of rest) this.union(this.line(first), this.line(at));
  }

  /** A refused line that is no part of what is written around it: a place of its own, so those lines save. */
  apart(at: LineAt): void {
    this.ofLine.set(lineKey(at), `alone ${lineKey(at)}`);
  }

  /**
   * A line written through the line at `on`, a style's styles.md line through its new lines or a new note's
   * notes.md line through the line that holds its [^N]: it saves with it or waits.
   */
  ride(row: LineAt, on: LineAt): void {
    this.ofLine.set(lineKey(row), this.line(on));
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

  /** The block each line that keeps one stands for, by "file:line": its anchor's, or the one it was paired with. */
  get kept(): ReadonlyMap<string, AnchorId> {
    return this.keeps;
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
