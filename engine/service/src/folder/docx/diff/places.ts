// Which changes a save keeps or holds together. A line that keeps its block is a place of its own. The new and
// deleted lines between two kept lines are one place, since they are written as one stretch: a table typed in place
// of tab lines, or a retyped paragraph. A moved line joins the place it left, so its deletion never saves without its
// insertion. A line the parser refused is the place of the blocks it names. A save applies a place whole or not at
// all.
import type { FolderChange, FolderLine, FolderProblem, LineAt } from "@agentic-office/contracts/folder";
import type { AnchorId } from "@agentic-office/types";
import { joined } from "../../../core/kept.ts";
import { asItWas, readOfFile, type BaseEntry, type BaseView } from "./base.ts";
import { deletedAlone } from "./deletions.ts";
import type { Seq } from "./seq.ts";

const lineKey = (at: LineAt): string => `${at.file}:${at.line}`;

/** A problem no line names stops the whole save. */
export const WHOLE = "*";

/** What stands in a file the agent wrote nothing in: each line's place, the block it holds, and each cell paragraph's. */
interface Standing {
  readonly ofLine: ReadonlyMap<string, string>;
  readonly keeps: ReadonlyMap<string, AnchorId>;
  readonly ofAnchor: ReadonlyMap<AnchorId, string>;
  /** Its last line's. */
  readonly last: AnchorId | null;
}
const standingBy = readOfFile<Standing>();

function standingIn(g: string, lines: readonly FolderLine[], view: BaseView): Standing {
  const ofLine = new Map<string, string>();
  const keeps = new Map<string, AnchorId>();
  const ofAnchor = new Map<AnchorId, string>();
  let last: AnchorId | null = null;
  for (const l of lines) {
    const base = l.kind === "attach" || l.anchor === "new" ? undefined : view.entries.get(l.anchor);
    // A ↳ line goes with the line it hangs on.
    last = base?.anchor ?? last;
    if (last === null || (base === undefined && l.kind !== "attach")) continue;
    ofLine.set(lineKey(l.at), `${g}:L${last}`);
    if (base === undefined) continue;
    keeps.set(lineKey(l.at), base.anchor);
    for (const cell of (base.cells ?? []).flat()) ofAnchor.set(cell, `${g}:L${base.anchor}`);
  }
  return { ofLine, keeps, ofAnchor, last };
}

export class Places {
  private readonly parent = new Map<string, string>();
  /** The files the agent wrote nothing in, by path; what the maps below say goes before what these do. */
  private readonly standing = new Map<string, Standing>();
  private readonly ofLine = new Map<string, string>();
  private readonly ofAnchor = new Map<AnchorId, string>();
  /** The block each kept line holds, by "file:line". */
  private readonly keeps = new Map<string, AnchorId>();
  /** A problem told on a line of the base, not of the agent's files: the place of the block it names. */
  readonly pinned: Map<FolderProblem, AnchorId> = new Map();

  private lineAt(at: LineAt): string | undefined {
    const key = lineKey(at);
    return this.ofLine.get(key) ?? this.standing.get(at.file)?.ofLine.get(key);
  }

  private anchorAt(a: AnchorId): string | undefined {
    return this.ofAnchor.get(a) ?? joined([...this.standing.values()].map((s) => s.ofAnchor)).get(a);
  }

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
  add(view: BaseView, seq: Seq, now: ReadonlyMap<string, readonly FolderLine[]>, parsed: readonly FolderProblem[] = []): void {
    const g = seq.group;
    const files = (view.files.get(g) ?? []).map((f) => f.path);
    // A file whose every line has the block it had stands as it did.
    const moved = new Set([...seq.refusedAt].map((at) => at.slice(0, at.lastIndexOf(":"))));
    for (const e of seq.entries) if (e.base?.line.at !== e.line.at) moved.add(e.line.at.file);
    for (const path of files) {
      const lines = now.get(path);
      if (lines === undefined || moved.has(path) || !asItWas(view, path, lines)) continue;
      this.standing.set(path, standingBy(view, path, lines, [g], () => standingIn(g, lines, view)));
    }
    const stands = (at: LineAt): boolean => this.standing.has(at.file);
    let gap = `${g}:G`;
    for (const e of seq.entries) {
      if (e.base !== null) gap = `${g}:G${e.base.anchor}`;
      if (stands(e.line.at)) continue;
      if (e.base !== null) {
        this.ofLine.set(lineKey(e.line.at), `${g}:L${e.base.anchor}`);
        this.keeps.set(lineKey(e.line.at), e.base.anchor);
        this.cellsOf(e.base, `${g}:L${e.base.anchor}`);
      } else this.ofLine.set(lineKey(e.line.at), gap);
    }
    // The body's last line is no entry: it holds the last section's page setup, and is a place of its own.
    if (seq.end !== undefined) this.ofLine.set(lineKey(seq.end.at), `${g}:E`);
    // A ↳ line goes with the line it hangs on. One the parser refused holds another line of the file (parse/joined.ts),
    // which the folder a save lays out would lose: it stops the whole save.
    const rank = (at: LineAt): number => files.indexOf(at.file) * 1_000_000 + at.line;
    for (const a of seq.attach) {
      if (stands(a.at)) continue;
      if (seq.refusedAt.has(lineKey(a.at))) {
        this.ofLine.set(lineKey(a.at), WHOLE);
        continue;
      }
      const above = seq.entries.findLast((e) => rank(e.line.at) < rank(a.at));
      const place = above === undefined ? undefined : this.lineAt(above.line.at);
      if (place !== undefined) this.ofLine.set(lineKey(a.at), place);
    }
    const kept = new Set(seq.entries.flatMap((e) => (e.base === null || stands(e.line.at) ? [] : [e.base.anchor])));
    const named = this.unread(view, seq, parsed, kept, rank);
    let left = `${g}:G`;
    for (const b of view.groups.get(g) ?? []) {
      if (stands(b.line.at) || kept.has(b.anchor)) left = `${g}:G${b.anchor}`;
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
      if (!e.moved || e.line.anchor === "new") continue;
      const [from, to] = [this.anchorAt(e.line.anchor), this.lineAt(e.line.at)];
      if (from !== undefined && to !== undefined) this.union(from, to);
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
      if (at === null || rank(at) < 0 || this.lineAt(at) !== undefined) continue;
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
        const was = this.anchorAt(a);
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
    const from = this.anchorAt(anchor);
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
    return this.find(this.lineAt(at) ?? `?${lineKey(at)}`);
  }

  ofChange(c: FolderChange): string {
    if (c.c === "deleted") {
      const a = c.anchors[0];
      const at = this.anchorAt(a as AnchorId);
      return at === undefined ? this.line(c.was[0] ?? { file: "", line: 0 }) : this.find(at);
    }
    if (c.c === "inserted") return this.line(c.at[0] ?? { file: "", line: 0 });
    return this.line(c.at);
  }

  /** The block each line that keeps one stands for, by "file:line": its anchor's, or the one it was paired with. */
  get kept(): ReadonlyMap<string, AnchorId> {
    return joined([...[...this.standing.values()].map((s) => s.keeps), this.keeps]);
  }

  /** The agent's lines in these places, as "file:line": what a save that holds them did not write. */
  linesIn(held: ReadonlySet<string>): Set<string> {
    const all = [...[...this.standing.values()].flatMap((s) => [...s.ofLine]).filter(([k]) => !this.ofLine.has(k)), ...this.ofLine];
    return new Set(all.flatMap(([k, place]) => (held.has(this.find(place)) ? [k] : [])));
  }

  /** The base's blocks in these places: a kept line's, a deleted or moved block's, and a held row's cells. */
  anchorsIn(held: ReadonlySet<string>): Set<AnchorId> {
    const kept = this.kept;
    const lines = [...this.linesIn(held)].flatMap((k) => kept.get(k) ?? []);
    const all = [...[...this.standing.values()].flatMap((s) => [...s.ofAnchor]).filter(([a]) => !this.ofAnchor.has(a)), ...this.ofAnchor];
    const gone = all.flatMap(([a, p]) => (held.has(this.find(p)) ? [a] : []));
    return new Set([...lines, ...gone]);
  }

  ofProblem(p: FolderProblem): string {
    const a = this.pinned.get(p);
    if (a !== undefined) return this.find(this.anchorAt(a) ?? WHOLE);
    return p.at === null ? WHOLE : this.line(p.at);
  }
}
