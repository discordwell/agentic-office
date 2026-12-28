// The blocks of a story as they were read of an earlier draft. A write leaves nearly every block's markup as it was: such
// a block says the same, and only its place among the part's tokens moves. So a story is read again where it changed.
import type { CellStyle } from "../styles/index.ts";
import { earlier, stirred, type Copied, type XmlTokens } from "../xml/index.ts";
import type { ControlProps } from "./controls.ts";
import type { Counted, Piece, Revision, ShapeProblem, WBlock, WPara, WSdtBlock, WTable } from "./model.ts";

/**
 * A block read whole, or those a field goes through, as a table of contents': reading them began and ended with no field
 * open, and no row's or cell's change was on what they stand in.
 */
export interface Known {
  readonly blocks: readonly WBlock[];
  /** The token the last of the elements they were read of begins at. */
  readonly last: number;
  /** How many tokens further they stand than they and `last` say. */
  readonly by: number;
  /** What they were read in: the cell's look, and the note they are of. */
  readonly cell: CellStyle | null;
  readonly note: string | null;
  /** What reading them counted outside every block. */
  readonly counted: Counted;
  /** One asked where a relationship leads. */
  readonly led: boolean;
}

/** What a story's blocks are read by, besides its part: the same objects read the same. */
export interface ReadBy {
  readonly sheet: object;
  /** Its relationships, and the pictures they lead to. */
  readonly rels: readonly unknown[];
}
interface Story extends ReadBy {
  readonly known: ReadonlyMap<number, Known>;
}

const STORIES = new WeakMap<XmlTokens, Story>();

export function keepStory(t: XmlTokens, by: ReadBy, known: ReadonlyMap<number, Known>): void {
  STORIES.set(t, { ...by, known });
}

const sameRels = (a: ReadBy, b: ReadBy): boolean => a.rels.length === b.rels.length && a.rels.every((r, k) => r === b.rels[k]);

/** Where a token of the old part is in the new one, less where it was; null for one that was not copied. */
function movedBy(copied: readonly Copied[], from: number, to: number): number | null {
  let [low, high] = [0, copied.length - 1];
  while (low < high) {
    const mid = (low + high + 1) >> 1;
    if ((copied[mid]?.from ?? 0) <= from) low = mid;
    else high = mid - 1;
  }
  const c = copied[low];
  return c !== undefined && c.from <= from && to < c.to ? c.at - c.from : null;
}

/** What is known of the blocks of a part from an earlier draft of it, by the token each stands at now. */
export function knownOf(t: XmlTokens, by: ReadBy): Map<number, Known> {
  // The same tokens, as a header has in every draft no edit wrote it in.
  const own = STORIES.get(t);
  if (own !== undefined && own.sheet === by.sheet && sameRels(own, by)) return new Map(own.known);
  const from = earlier(t, (was) => {
    const story = STORIES.get(was);
    return story?.sheet === by.sheet ? { story, was } : undefined;
  });
  if (from === null) return new Map();
  const { story, was } = from.was;
  const led = sameRels(story, by);
  // All before and after what an edit stirred stands where it stood.
  const { from: a, to: b } = stirred(from.copied, was.count);
  const out = new Map(story.known);
  const there: [number, Known][] = [];
  for (const [at, k] of story.known) {
    const to = was.pair[k.last + k.by] ?? at;
    const gone = k.led && !led;
    if (!gone && (to < a || at >= b)) continue;
    out.delete(at);
    const moved = gone ? null : movedBy(from.copied, at, to);
    if (moved !== null) there.push([at + moved, moved === 0 ? k : { ...k, by: k.by + moved }]);
  }
  for (const [at, k] of there) out.set(at, k);
  return out;
}

/** The pieces that pieces moved were read as first: what is worked out of their words alone can be kept by these. */
const FIRST = new WeakMap<readonly Piece[], readonly Piece[]>();
export const firstRead = (pieces: readonly Piece[]): readonly Piece[] => FIRST.get(pieces) ?? pieces;

/** Whether two paragraphs of drafts of one file have the same markup, as a write copied it from the one to the other. */
export const isCopy = (a: WPara, b: WPara): boolean => a === b || firstRead(a.pieces) === firstRead(b.pieces);

const FIRST_BLOCK = new WeakMap<WBlock, WBlock>();
/** Whether two blocks of drafts of one file are one that a write left as it was, whatever its place among the tokens. */
export const isMoved = (a: WBlock | undefined, b: WBlock | undefined): boolean =>
  a !== undefined && b !== undefined && (FIRST_BLOCK.get(a) ?? a) === (FIRST_BLOCK.get(b) ?? b);

/** The block `by` tokens further on. */
export function moved(block: WBlock, by: number): WBlock {
  if (by === 0) return block;
  const now = new Mover(by).block(block);
  FIRST_BLOCK.set(now, FIRST_BLOCK.get(block) ?? block);
  return now;
}

class Mover {
  private readonly by: number;
  private readonly seen = new Map<Revision, Revision>();

  constructor(by: number) {
    this.by = by;
  }

  /** A place, where there is one. */
  private at(i: number): number {
    return i < 0 ? i : i + this.by;
  }

  block(b: WBlock): WBlock {
    return b.k === "p" ? this.para(b) : b.k === "tbl" ? this.table(b) : this.sdt(b);
  }

  private revision(r: Revision): Revision {
    const had = this.seen.get(r);
    if (had !== undefined) return had;
    const now = { ...r, at: r.at + this.by };
    this.seen.set(r, now);
    return now;
  }
  private mark(r: Revision | null): Revision | null {
    return r === null ? null : this.revision(r);
  }
  private revs(revs: readonly Revision[]): readonly Revision[] {
    return revs.length === 0 ? revs : revs.map((r) => this.revision(r));
  }
  private shapes(shapes: readonly ShapeProblem[]): readonly ShapeProblem[] {
    return shapes.length === 0 ? shapes : shapes.map((s) => ({ ...s, at: s.at + this.by }));
  }

  private para(p: WPara): WPara {
    return {
      ...p,
      at: p.at + this.by,
      sect: this.at(p.sect),
      mark: this.mark(p.mark),
      markFormat: this.mark(p.markFormat),
      pieces: this.pieces(p.pieces),
      shapes: this.shapes(p.shapes),
      ...(p.held === undefined ? {} : { held: this.sdt(p.held) }),
    };
  }

  private table(t: WTable): WTable {
    const rows = t.rows.map((r) => ({
      ...r,
      at: r.at + this.by,
      mark: this.mark(r.mark),
      cells: r.cells.map((c) => ({ ...c, at: c.at + this.by, mark: this.mark(c.mark), blocks: c.blocks.map((b) => this.block(b)) })),
    }));
    return { ...t, at: t.at + this.by, rows };
  }

  private sdt(s: WSdtBlock): WSdtBlock {
    return { ...s, at: s.at + this.by, props: this.control(s.props), blocks: s.blocks.map((b) => this.block(b)) };
  }

  private control(c: ControlProps): ControlProps {
    return {
      ...c,
      pr: this.at(c.pr),
      showing: this.at(c.showing),
      content: this.at(c.content),
      box: c.box === null ? null : { ...c.box, at: this.at(c.box.at) },
      date: c.date === null ? null : { ...c.date, at: this.at(c.date.at) },
    };
  }

  private pieces(pieces: readonly Piece[]): readonly Piece[] {
    const now = pieces.map((p) => this.piece(p));
    FIRST.set(now, firstRead(pieces));
    return now;
  }

  private piece(p: Piece): Piece {
    switch (p.k) {
      case "text":
      case "tab":
      case "break":
        return { ...p, run: p.run + this.by, el: p.el + this.by, revs: this.revs(p.revs), format: this.mark(p.format) };
      case "object":
        return {
          ...p,
          run: p.run + this.by,
          el: p.el + this.by,
          revs: this.revs(p.revs),
          format: this.mark(p.format),
          inner: p.inner.length === 0 ? p.inner : p.inner.map((b) => this.block(b)),
          ...(p.within === undefined ? {} : { within: p.within.map((x) => ({ ...x, revs: this.revs(x.revs) })) }),
        };
      case "field":
        return {
          ...p,
          at: p.at + this.by,
          end: this.at(p.end),
          revs: this.revs(p.revs),
          result: this.pieces(p.result),
          ...(p.form === undefined ? {} : { form: { ...p.form, at: p.form.at + this.by } }),
        };
      case "link":
        return {
          ...p,
          at: p.at + this.by,
          children: this.pieces(p.children),
          ...(p.field === undefined ? {} : { field: { ...p.field, last: this.at(p.field.last), end: this.at(p.field.end) } }),
        };
      case "control":
        return { ...p, at: p.at + this.by, props: this.control(p.props), children: this.pieces(p.children), revs: this.revs(p.revs) };
      case "mark":
        return { ...p, at: p.at + this.by };
    }
  }
}
