// From the document model to the view: each story's blocks in reading order. A table counts one block and each
// row one more; a cell (table-view.ts), its blocks and a nested table share their row's ordinal. A unit or section
// mark held by a paragraph shares the paragraph's ordinal. A paragraph that a pending change deletes whole is not shown, and its
// changes are listed under the next text block shown, or the last one when none follows; so is a table every row of
// which a pending change deletes. A deleted row of a table that keeps a row stays at its place on the rows
// (table-view.ts). A row's or a cell's pending insertion, and a cell's deletion, are listed under the next text block,
// the cell kept; a cell merge is counted as a format change. A block content control is one opaque block that keeps
// its paragraphs' texts for a table of contents, and its list items still count; one whose every paragraph a pending
// change deletes whole is not shown, as Accept takes it.
// A note whose every reference a pending change deletes is not shown, as Accept takes it.
// The block that lists a paragraph deleted whole lists its comments too, and names the paragraph (ViewText.gone), so a
// comment can be put on its struck words from that block's line (comments/struck.ts).
import type { Editability, Place } from "@agentic-office/contracts";
import { atOnce, type Steps } from "@agentic-office/contracts/turns";
import type { BlockKind, BlockPath, StoryScope } from "@agentic-office/types";
import { earlier } from "../xml/index.ts";
import { removes } from "../revisions/read/shape.ts";
import { ListCounter, paragraphStyleName, tableStyleName } from "../styles/index.ts";
import {
  allPieces,
  attr,
  fieldName,
  firstRead,
  isMoved,
  placesAmong,
  type ObjectPiece,
  type Piece,
  type Revision,
  type Story,
  type WBlock,
  type WDoc,
  type WPara,
  type WSdtBlock,
  type WTable,
} from "../wml/index.ts";
import { alike as saysTheSame, keptSteps } from "../kept.ts";
import { boxForms, boxWords, plainParts } from "./box-words.ts";
import { headingOf, listOf, sectionFacts } from "./describe.ts";
import { storyLock } from "./lock.ts";
import type { CountedItem, HeldText, StoryView, ViewBlock, ViewBody, ViewSource, ViewText } from "./model.ts";
import { pendingOf, present, type Presented, type RawPending } from "./present.ts";
import { rowDeleted, viewTable, type CellContext, type TableHost } from "./table-view.ts";

/** Every story but the comments' is edited as text; policy may then protect a header or footer (policy.ts). */
export function storyEditability(scope: StoryScope): Editability {
  return scope === "cmt" ? { edit: false, why: "read_only_scope" } : { edit: true };
}

class Flattener implements TableHost {
  readonly blocks: ViewBlock[] = [];
  readonly counted = new Map<number, CountedItem>();
  private ordinal = 0;
  private heading: { readonly under: string; readonly ordinal: number } | null = null;
  private carried: RawPending[] = [];
  /** The note the paragraph before stands in (noteAt), in a story of notes. */
  private note: string | null = null;
  private gone: { paras: WPara[]; comments: ViewText["comments"][number][] } = {
    paras: [],
    comments: [],
  };
  private readonly attached = new Set<string>();
  /** The first block that one past a mark after it changed, and how many blocks were shown at the last mark. */
  private late = Number.POSITIVE_INFINITY;
  private marked = 0;
  private counter: ListCounter;
  /** The lists as Word counts them while the pending changes are open, from the first item on that one of them deletes. */
  private open: ListCounter | null = null;
  private readonly story: Story;
  readonly wdoc: WDoc;
  private readonly editable: Editability;
  /** In a notes story: the notes left out, as "fn:<w:id>" or "en:<w:id>". */
  private readonly hidden: ReadonlySet<string>;

  constructor(story: Story, wdoc: WDoc) {
    this.story = story;
    this.wdoc = wdoc;
    this.counter = new ListCounter(wdoc.numbering, wdoc.sheet);
    this.editable = storyEditability(story.scope);
    this.hidden = story.scope === "fn" || story.scope === "en" ? deletedNotes(wdoc) : new Set();
  }

  get total(): number {
    return this.ordinal;
  }

  placeOf(ordinal: number): Place {
    const h = this.heading;
    return h === null
      ? { under: null, nth: ordinal }
      : { under: h.under, nth: ordinal - h.ordinal + 1 };
  }

  add(
    path: BlockPath,
    kind: BlockKind,
    ordinal: number,
    place: Place,
    body: ViewBody,
    source: ViewSource,
    editable: Editability,
  ): number {
    this.blocks.push({
      scope: this.story.scope,
      path,
      kind,
      ordinal,
      place,
      editable,
      body,
      source,
    });
    return this.blocks.length - 1;
  }

  structural(why: "structural" | "opaque" | "protected_part"): Editability {
    return this.editable.edit ? { edit: false, why } : this.editable;
  }

  private shown(b: WBlock, path: BlockPath, cell: CellContext | null): number[] {
    return b.k === "p" ? this.paragraph(b, path, cell) : b.k === "tbl" ? this.table(b, path, cell) : this.sdt(b, path, cell);
  }

  /** The blocks of a container. Returns the view indexes of its direct blocks: a table's own, not its rows'. */
  container(blocks: readonly WBlock[], prefix: BlockPath, cell: CellContext | null): number[] {
    return atOnce(this.steps(blocks, prefix, cell));
  }

  *steps(blocks: readonly WBlock[], prefix: BlockPath, cell: CellContext | null): Steps<number[]> {
    const direct: number[] = [];
    let j = 0;
    for (const b of blocks) {
      yield;
      const path = [...prefix, j];
      const shown = this.shown(b, path, cell);
      if (shown.length === 0) continue;
      direct.push(...shown);
      j++;
    }
    return direct;
  }

  /** The story's blocks, going on from what an earlier draft of it left where the two are the same. */
  *run(was: Flat | null): Steps<Flat> {
    const { blocks } = this.story;
    const marks: Mark[] = [];
    const old = new Map((was?.marks ?? []).map((m) => [m.at, m] as const));
    /** The first block from `k` on that is another than the earlier draft's at its place. */
    const otherFrom = (k: number): number => {
      while (k < blocks.length && (blocks[k] === was?.story.blocks[k] || isMoved(blocks[k], was?.story.blocks[k]))) k++;
      return k;
    };
    let other = was === null ? 0 : otherFrom(0);
    let j = 0;
    for (let k = 0; k < blocks.length; k++) {
      yield;
      if (k % STEP === 0) {
        if (was !== null && other < k) other = otherFrom(k);
        const there = old.get(k);
        if (was !== null && there !== undefined && other > k && this.isAt(there, j)) {
          // The earlier draft's blocks are taken over to its end, or to the last mark before a block that is another.
          if (other === blocks.length && was.story.blocks.length === blocks.length && was.late === Number.POSITIVE_INFINITY) {
            marks.push(...this.takeOver(was, there, null));
            this.ordinal = was.total;
            return this.flat(was, marks);
          }
          // Its last block is read anew, since one that ends the story can say more.
          const to = was.marks.findLast((m) => m.clean && m.at <= other && m.at < blocks.length && m.view <= was.late);
          if (to !== undefined && to.at > k) {
            marks.push(...this.takeOver(was, there, to));
            this.goOn(to);
            j = to.j;
            k = to.at;
          }
        }
        marks.push(this.mark(k, j));
        this.marked = this.blocks.length;
      }
      const b = blocks[k];
      if (b === undefined || (this.hidden.size > 0 && this.hidden.has(noteAt(this.story, b.at) ?? ""))) continue;
      if (this.shown(b, [j], null).length > 0) j++;
    }
    this.settleCarry();
    return this.flat(was, marks);
  }

  private flat(was: Flat | null, marks: readonly Mark[]): Flat {
    const { wdoc, story, late, ordinal: total } = this;
    // A block made anew that says what the earlier draft's says at its place is that one.
    was?.blocks.forEach((old, i) => {
      const now = this.blocks[i];
      if (now !== undefined && old !== now && isSame(old, now)) this.blocks[i] = old;
    });
    return { wdoc, story, blocks: this.blocks, counted: this.counted, marks, late, total };
  }

  private mark(at: number, j: number): Mark {
    const clean = this.carried.length === 0 && this.gone.paras.length === 0;
    const { ordinal, heading, counter, open } = this;
    const counters = { counter: counter.copy(), open: open?.copy() ?? null, counted: this.counted.size };
    return { at, j, view: this.blocks.length, ordinal, heading, clean, attached: [...this.attached], ...counters };
  }

  /** Takes over the blocks and the counted items of an earlier draft from one mark to another, or to its end; and gives its marks there. */
  private takeOver(was: Flat, from: Mark, to: Mark | null): Mark[] {
    // An edit before the mark can have made an item of a list a plain paragraph, or one of a paragraph.
    const more = this.counted.size - from.counted;
    const now = movedOf(was, this.story, from.at, to?.at ?? this.story.blocks.length);
    for (const b of movedBlocks(was.blocks.slice(from.view, to?.view), now)) this.blocks.push(b);
    const at = new Map([...now].flatMap(([a, b]) => (isPara(a) && isPara(b) ? [[a.at, b.at]] : [])));
    for (const [p, item] of [...was.counted].slice(from.counted, to?.counted)) this.counted.set(at.get(p) ?? p, item);
    const marks = was.marks.slice(was.marks.indexOf(from), to === null ? undefined : was.marks.indexOf(to));
    return more === 0 ? marks : marks.map((m) => ({ ...m, counted: m.counted + more }));
  }

  /** Goes on as the blocks before a mark leave it. */
  private goOn(m: Mark): void {
    this.ordinal = m.ordinal;
    this.heading = m.heading;
    for (const id of m.attached) this.attached.add(id);
    this.counter = m.counter.copy();
    this.open = m.open?.copy() ?? null;
  }

  private isAt(m: Mark, j: number): boolean {
    const [a, b] = [this.heading, m.heading];
    return (
      m.clean &&
      this.carried.length === 0 &&
      this.gone.paras.length === 0 &&
      j === m.j &&
      this.blocks.length === m.view &&
      this.ordinal === m.ordinal &&
      a?.under === b?.under &&
      a?.ordinal === b?.ordinal &&
      this.attached.size === m.attached.length &&
      m.attached.every((id) => this.attached.has(id)) &&
      this.counter.isAt(m.counter) &&
      (m.open === null ? this.open === null : this.open?.isAt(m.open) === true)
    );
  }

  /** Changes a block shown before. Where one past a mark does, no later draft goes on from between the two. */
  private change(at: number, b: ViewBlock): void {
    this.blocks[at] = b;
    if (at < this.marked) this.late = Math.min(this.late, at);
  }

  /** Lists the changes of a paragraph deleted whole that no text block follows under the last text block shown. */
  settleCarry(since = -1): void {
    const at = this.blocks.findLastIndex((b, k) => k > since && b.body.k === "text");
    const last = this.blocks[at];
    const body = last?.body;
    if (this.carried.length === 0 || last === undefined || body?.k !== "text") return;
    const pending = [...body.pending, ...this.carried];
    this.change(at, { ...last, body: listing({ ...body, pending }, this.gone) });
    this.carried = [];
    this.gone = { paras: [], comments: [] };
  }

  /** Paragraphs deleted whole, whose comments the next text block lists with their changes. */
  carryGone(paras: readonly WPara[]): void {
    for (const p of paras) {
      this.gone.paras.push(p);
      this.gone.comments.push(...this.ownComments(p));
    }
  }

  /** Paragraphs deleted whole whose changes text block `at` lists already: it lists them and their comments too. */
  giveGone(at: number, paras: readonly WPara[]): void {
    const body = this.blocks[at]?.body;
    if (body?.k !== "text" || paras.length === 0) return;
    this.setBody(at, listing(body, { paras, comments: paras.flatMap((p) => this.ownComments(p)) }));
  }

  /** The comments a paragraph lists that no block before it listed. */
  private ownComments(p: WPara): ViewText["comments"][number][] {
    return present(p.pieces, this.wdoc).comments.filter((c) => this.attach(c.id));
  }

  nextOrdinal(cell: CellContext | null): number {
    if (cell !== null) return cell.ordinal;
    this.ordinal += 1;
    return this.ordinal;
  }

  /**
   * A new last paragraph holds the old last one's mark, whose look its w:pPrChange records (revisions/write/blocks.ts
   * endProps): that change is part of the paragraph break its author inserted before it, decided with it.
   */
  private endLook(p: WPara): void {
    const f = p.markFormat;
    if (f === null || p.mark !== null || p !== this.story.blocks.at(-1)) return;
    const at = this.blocks.findLastIndex((b) => b.body.k === "text");
    const body = this.blocks[at]?.body;
    if (body?.k !== "text") return;
    const pending = body.pending.map((x) =>
      x.kind === "para_mark_insertion" && x.author === (f.author ?? "") && x.date === (f.date ?? "")
        ? { ...x, parts: [...(x.parts ?? []), pendingOf(f, "").key] }
        : x,
    );
    this.setBody(at, { ...body, pending });
  }

  /** Counts a paragraph in its list. */
  private countedIn(p: WPara, pStyle: string | null): ViewText["list"] {
    const item = listOf(this.wdoc, this.counter, p, pStyle);
    if (item === null) return null;
    this.counted.set(p.at, item);
    return { listId: item.listId, level: item.level, label: item.label };
  }

  /**
   * A paragraph moved to its story's end keeps the mark that stood there, and the break before it is marked inserted:
   * that break is part of the move, decided with it.
   */
  private endMove(p: WPara, pending: readonly RawPending[]): readonly RawPending[] {
    const move = p.mark === null && p === this.story.blocks.at(-1) ? pending.find((x) => x.kind === "move") : undefined;
    const at = this.blocks.findLastIndex((b) => b.body.k === "text");
    const body = this.blocks[at]?.body;
    if (move === undefined || body?.k !== "text") return pending;
    const mark = body.pending.find((x) => x.kind === "para_mark_insertion" && x.author === move.author && x.date === move.date);
    if (mark === undefined) return pending;
    this.setBody(at, { ...body, pending: body.pending.filter((x) => x !== mark) });
    return pending.map((x) => (x === move ? { ...x, parts: [...(x.parts ?? []), mark.key, ...(mark.parts ?? [])] } : x));
  }

  private paragraph(p: WPara, path: BlockPath, cell: CellContext | null): number[] {
    this.endLook(p);
    const shown = present(p.pieces, this.wdoc);
    const pres = { ...shown, pending: this.endMove(p, shown.pending) };
    const markPending =
      p.mark === null ? [] : [{ ...pendingOf(p.mark, ""), kind: markKind(p.mark.kind) }];
    if (deletedWhole(p, pres)) {
      this.countGone([p]);
      this.carry([...pres.pending, ...markPending]);
      this.carryGone([p]);
      return [];
    }
    const ordinal = this.nextOrdinal(cell);
    const pStyle = p.styleId ?? this.wdoc.sheet.defaultParagraph;
    const level = cell === null ? headingOf(this.wdoc.sheet, p, pStyle) : null;
    const { list, labelNow } = this.count(p, pres);
    if (level !== null) {
      const label = list?.label ?? null;
      this.heading = { under: label === null ? pres.text : `${label} ${pres.text}`, ordinal };
    }
    const at = { path, ordinal, place: cell?.place ?? this.placeOf(ordinal) };
    const out: number[] = [];
    if (pres.content || (pres.units.length === 0 && p.sect < 0)) {
      const body = this.textBody(p, pres, cell, level, { list, ...(labelNow === undefined ? {} : { labelNow }) }, markPending);
      const kind = level !== null ? "heading" : list !== null ? "list_item" : "paragraph";
      out.push(this.add(path, kind, ordinal, at.place, body, { k: "p", para: p }, this.editable));
    }
    const alone = pres.comments.filter((c) => this.attach(c.id));
    pres.units.forEach((unit, m) => out.push(this.unit(unit, p, [...path, m], ordinal, at.place, m === 0 ? alone : [])));
    if (p.sect >= 0) out.push(this.sectionMark(p, [...path, pres.units.length], ordinal, at.place));
    return out;
  }

  private textBody(
    p: WPara,
    pres: Presented,
    cell: CellContext | null,
    level: number | null,
    list: Pick<ViewText, "list" | "labelNow">,
    markPending: readonly RawPending[],
  ): ViewText {
    const body: ViewText = {
      k: "text",
      text: pres.text,
      inline: pres.inline,
      style: cell?.style ?? paragraphStyleName(this.wdoc.sheet, p.styleId),
      headingLevel: level,
      ...list,
      cell: cell === null ? null : { table: cell.table, row: cell.row, column: cell.column },
      facts: cell?.merged === true ? [...pres.facts, "in_merged_cell"] : pres.facts,
      pending: [...this.carried, ...pres.pending, ...markPending],
      comments: pres.comments.filter((c) => this.attach(c.id)),
      ...(cell === null ? this.opens(p) : {}),
    };
    this.carried = [];
    const gone = this.gone;
    this.gone = { paras: [], comments: [] };
    return gone.paras.length === 0
      ? asBefore(p, body)
      : { ...body, gone: gone.paras, comments: [...gone.comments, ...body.comments] };
  }

  /** The note that `p` is the first paragraph of, where its text lacks the mark of it. */
  private opens(p: WPara): Pick<ViewText, "opens"> {
    const { scope } = this.story;
    if (scope !== "fn" && scope !== "en") return {};
    const note = noteAt(this.story, p.at);
    const first = note !== this.note;
    this.note = note;
    const n = note === null ? undefined : this.wdoc.noteNumbers.get(note);
    const marked = p.pieces.some((x) => x.k === "object" && x.note?.own === true);
    return first && !marked && n !== undefined ? { opens: `⟦${scope} ${n}⟧` } : {};
  }

  private sectionMark(p: WPara, path: BlockPath, ordinal: number, place: Place): number {
    const body: ViewBody = { k: "section_mark", facts: sectionFacts(this.story.named, p.sect) };
    const source: ViewSource = { k: "sect", para: p };
    return this.add(
      path,
      "section_mark",
      ordinal,
      place,
      body,
      source,
      this.structural("protected_part"),
    );
  }

  private attach(id: string): boolean {
    if (this.attached.has(id)) return false;
    this.attached.add(id);
    return true;
  }

  /** `comments`: those of its paragraph that no block of words lists. */
  private unit(u: ObjectPiece, p: WPara, path: BlockPath, ordinal: number, place: Place, comments: ViewText["comments"]): number {
    const words = boxWords(u.inner);
    const said = [...comments, ...this.commentsIn(u.inner)];
    const plain =
      u.construct === "textbox" && words.length > 0
        ? plainParts(boxForms(this.story, this.wdoc, u))
        : [];
    const body: ViewBody = {
      k: "opaque",
      construct: u.construct,
      description: u.label,
      altText: u.alt === null ? "n/a" : u.alt === "" ? "absent" : "present",
      ...(u.alt === null || u.alt === "" ? {} : { alt: u.alt }),
      ...(words.length === 0 ? {} : { words }),
      ...(plain.length === 0 ? {} : { plain }),
      ...(said.length === 0 ? {} : { comments: said }),
    };
    const source: ViewSource = { k: "object", piece: u, para: p };
    return this.add(path, "opaque", ordinal, place, body, source, this.structural("opaque"));
  }

  /** Counts a shown paragraph as an item of its list, where it is one: with the pending changes decided, and open. */
  private count(p: WPara, pres: Presented): Pick<ViewText, "list" | "labelNow"> {
    if (endsSectionAlone(p, pres)) return { list: null };
    const pStyle = p.styleId ?? this.wdoc.sheet.defaultParagraph;
    const joins = joinsNext(p);
    if (joins) this.open ??= this.counter.copy();
    const now = this.open === null ? null : listOf(this.wdoc, this.open, p, pStyle);
    const list = joins ? null : this.countedIn(p, pStyle);
    return now === null || now.label === null || now.label === list?.label ? { list } : { list, labelNow: now.label };
  }

  /** Counts the items that a pending change deletes, as Word does until it is decided. */
  countGone(blocks: readonly WBlock[]): void {
    this.open ??= this.counter.copy();
    for (const b of blocks) {
      if (b.k === "sdt") this.countGone(b.blocks);
      else if (b.k === "tbl") for (const row of b.rows) for (const c of row.cells) this.countGone(c.blocks);
      else if (!endsSectionAlone(b, present(b.pieces, this.wdoc))) listOf(this.wdoc, this.open, b, b.styleId ?? this.wdoc.sheet.defaultParagraph);
    }
  }

  /**
   * Advances the list counter through blocks shown as one opaque unit, so the items after them keep their numbers;
   * their paragraphs, each with its text and its list label, into `held`.
   */
  private countLists(blocks: readonly WBlock[], held: HeldText[]): HeldText[] {
    for (const b of blocks) {
      if (b.k === "sdt") this.countLists(b.blocks, held);
      else if (b.k === "tbl") {
        for (const row of b.rows)
          for (const c of row.cells)
            if (rowDeleted(row)) this.countGone(c.blocks);
            else this.countLists(c.blocks, held);
      } else {
        const pres = present(b.pieces, this.wdoc);
        if (deletedWhole(b, pres)) {
          this.countGone([b]);
          continue;
        }
        const { list } = this.count(b, pres);
        held.push({ para: b, text: pres.text, label: list?.label ?? null });
      }
    }
    return held;
  }

  /** The comments on what an object or a block content control holds, those in a text box inside it too. */
  private commentsIn(blocks: readonly WBlock[]): ViewText["comments"][number][] {
    return blocks.flatMap((b) => {
      if (b.k === "sdt") return this.commentsIn(b.blocks);
      if (b.k === "tbl") return b.rows.flatMap((r) => r.cells.flatMap((c) => this.commentsIn(c.blocks)));
      const { comments, units } = present(b.pieces, this.wdoc);
      return [...comments.filter((c) => this.attach(c.id)), ...units.flatMap((u) => this.commentsIn(u.inner))];
    });
  }

  private sdt(s: WSdtBlock, path: BlockPath, cell: CellContext | null): number[] {
    if (goneWhole(s, this.wdoc)) {
      for (const p of parasOf(s.blocks)) this.paragraph(p, path, cell);
      return [];
    }
    const held = this.countLists(s.blocks, []);
    const comments = this.commentsIn(s.blocks);
    const ordinal = this.nextOrdinal(cell);
    const place = cell?.place ?? this.placeOf(ordinal);
    const contents = holdsContents(s);
    const description = contents
      ? "table of contents"
      : `block content control${s.tag === "" ? "" : ` "${s.tag}"`}`;
    // A table of contents repeats the headings' words, which their own lines show.
    const words = contents ? [] : boxWords(s.blocks);
    const body: ViewBody = {
      k: "opaque",
      construct: "control.block",
      description,
      altText: "n/a",
      ...(held.length === 0 ? {} : { held }),
      ...(comments.length === 0 ? {} : { comments }),
      ...(words.length === 0 ? {} : { words }),
    };
    return [
      this.add(
        path,
        "opaque",
        ordinal,
        place,
        body,
        { k: "sdt", sdt: s },
        this.structural("opaque"),
      ),
    ];
  }

  /** A table: its block, its rows' and its cells' (table-view.ts). */
  private table(t: WTable, path: BlockPath, cell: CellContext | null): number[] {
    return viewTable(this, t, path, cell, tableStyleName(this.wdoc.sheet, t.styleId));
  }

  carry(pending: readonly RawPending[]): void {
    this.carried.push(...pending.map((p): RawPending => ({ ...p, carried: true })));
  }

  setBody(at: number, body: ViewBody): void {
    const b = this.blocks[at];
    if (b !== undefined) this.change(at, { ...b, body });
  }
}

const BODIES = new WeakMap<readonly Piece[], ViewText>();

const alike = <T extends object>(a: T, b: T): boolean => {
  if (a === b) return true;
  const keys = Object.keys(a) as (keyof T)[];
  return keys.length === Object.keys(b).length && keys.every((k) => a[k] === b[k]);
};
const allAlike = <T extends object>(a: readonly T[], b: readonly T[]): boolean => a.length === b.length && a.every((x, k) => alike(x, b[k] as T));

/** A paragraph's body, the very one it had in an earlier draft where it is the same: what is made of it is kept by it. */
function asBefore(p: WPara, body: ViewText): ViewText {
  const key = firstRead(p.pieces);
  const had = BODIES.get(key);
  const same =
    had !== undefined &&
    had.text === body.text &&
    had.inline === body.inline &&
    had.style === body.style &&
    had.opens === body.opens &&
    had.headingLevel === body.headingLevel &&
    had.labelNow === body.labelNow &&
    (had.list === body.list || (had.list !== null && body.list !== null && alike(had.list, body.list))) &&
    (had.cell === body.cell || (had.cell !== null && body.cell !== null && alike(had.cell, body.cell))) &&
    alike(had.facts, body.facts) &&
    allAlike(had.pending, body.pending) &&
    allAlike(had.comments, body.comments);
  if (same) return had;
  BODIES.set(key, body);
  return body;
}

/**
 * A paragraph whose mark a pending change removes: accepted, its text joins the next paragraph, which keeps its own
 * properties (revisions/write/merges.ts), so it is no list item of its own and its label is not counted.
 */
function joinsNext(p: WPara): boolean {
  return p.mark !== null && removes([p.mark]);
}

/** An empty paragraph that ends a section: Word prints no number on it and counts none, whatever its style or list. */
const endsSectionAlone = (p: WPara, pres: Presented): boolean =>
  p.sect >= 0 && !pres.content && pres.units.length === 0;

interface Gone {
  readonly paras: readonly WPara[];
  readonly comments: readonly ViewText["comments"][number][];
}

/** A text body that lists paragraphs deleted whole after its own, and their comments after its own. */
const listing = (body: ViewText, gone: Gone): ViewText =>
  gone.paras.length === 0
    ? body
    : {
        ...body,
        gone: [...(body.gone ?? []), ...gone.paras],
        comments: [...body.comments, ...gone.comments],
      };

/** Whether a pending change takes away all this piece shows. */
const goes = (x: Piece): boolean =>
  x.k === "link" || x.k === "control"
    ? x.children.every(goes)
    : x.k === "field"
      ? removes(x.revs) || x.result.every(goes)
      : x.k === "mark" || removes(x.revs);

/** Whether all paragraph `p` holds is struck part of a field that began before it and goes on after it. */
const struckWithin = (p: WPara): boolean =>
  p.pieces.every((x) => goes(x) && (x.k !== "field" || (x.at < p.at && x.end < 0)));

/** A paragraph a pending change deletes whole: its mark and all it shows, as an entry of a table of contents is. */
function deletedWhole(p: WPara, pres: Presented): boolean {
  if (p.mark === null || !removes([p.mark]) || pres.units.length > 0) return false;
  return !pres.content || struckWithin(p);
}

/** The paragraphs of a control, those of the controls in it too. */
const parasOf = (blocks: readonly WBlock[]): WPara[] => blocks.flatMap((b) => (b.k === "p" ? [b] : b.k === "sdt" ? parasOf(b.blocks) : []));
/** The paragraphs of a control that a pending change deletes whole or put in: a decision can take them with their comments, and leave the control. */
export const goneIn = (s: WSdtBlock, wdoc: WDoc): WPara[] => parasOf(s.blocks).filter((p) => p.mark?.kind === "ins" || deletedWhole(p, present(p.pieces, wdoc)));

/** A control every paragraph of which, and of the controls in it, a pending change deletes whole: Accept takes it with them. */
const goneWhole = (s: WSdtBlock, wdoc: WDoc): boolean =>
  s.blocks.length > 0 &&
  s.blocks.every((b) => (b.k === "p" ? deletedWhole(b, present(b.pieces, wdoc)) : b.k === "sdt" && goneWhole(b, wdoc)));

const tocIn = (pieces: readonly Piece[]): boolean =>
  pieces.some((p) =>
    p.k === "field"
      ? fieldName(p.instr) === "TOC"
      : (p.k === "link" || p.k === "control") && tocIn(p.children),
  );

/** A control that holds a TOC field: Word's table of contents. */
const holdsContents = (s: WSdtBlock): boolean =>
  s.blocks.some((b) => (b.k === "p" ? tocIn(b.pieces) : b.k === "sdt" && holdsContents(b)));

/** The note a token of a notes story lies in, as "fn:<w:id>" or "en:<w:id>", or null. */
export function noteAt(story: Story, token: number): string | null {
  const n = story.named;
  for (let a = token; a >= 0; a = n.t.parent[a] ?? -1)
    if (n.name[a] === "w:footnote" || n.name[a] === "w:endnote")
      return `${story.scope}:${attr(n, a, "w", "id") ?? ""}`;
  return null;
}

/**
 * The notes a reader of the accepted view leaves out: each whose every reference in the body, the headers and the
 * footers sits in a pending deletion. Accept takes them (revisions/write/notes.ts), so the accepted file has none.
 */
export function deletedNotes(wdoc: WDoc): Set<string> {
  if (wdoc.stories.every((s) => placesAmong(s.named, ["w:footnoteReference", "w:endnoteReference"]).length === 0)) return new Set();
  const live = new Set<string>();
  const gone = new Set<string>();
  for (const s of wdoc.stories) {
    if (s.scope === "fn" || s.scope === "en" || s.scope === "cmt") continue;
    for (const p of allPieces(s.blocks))
      if (p.k === "object" && p.note !== null && !p.note.own)
        (removes(p.revs) ? gone : live).add(`${p.note.kind}:${p.note.id}`);
  }
  return new Set([...gone].filter((k) => !live.has(k)));
}

function markKind(kind: Revision["kind"]): RawPending["kind"] {
  if (kind === "ins") return "para_mark_insertion";
  if (kind === "del") return "para_mark_deletion";
  return "move";
}

/** How a story's blocks begin at one of its own: what those before it leave to it. */
interface Mark {
  /** The block, by its place in the story, the path it is shown at, and how many blocks are shown before it. */
  readonly at: number;
  readonly j: number;
  readonly view: number;
  readonly ordinal: number;
  readonly heading: { readonly under: string; readonly ordinal: number } | null;
  /** No change or comment of a paragraph deleted whole waits for a block to list it. */
  readonly clean: boolean;
  readonly attached: readonly string[];
  readonly counter: ListCounter;
  readonly open: ListCounter | null;
  /** How many items were counted before it. */
  readonly counted: number;
}
interface Flat {
  readonly wdoc: WDoc;
  readonly story: Story;
  readonly blocks: readonly ViewBlock[];
  readonly counted: ReadonlyMap<number, CountedItem>;
  readonly marks: readonly Mark[];
  readonly late: number;
  readonly total: number;
}
/** So many of a story's blocks from one mark to the next. */
const STEP = 128;
const FLATS = new WeakMap<Story["named"]["t"], Flat>();

const isPara = (x: object): x is WPara => "k" in x && x.k === "p";

/** What blocks [from, to) of the earlier draft's story hold, each by what stands in the story in its place now, where that is another. */
function movedOf(was: Flat, story: Story, from: number, to: number): ReadonlyMap<object, object> {
  const now = new Map<object, object>();
  const pair = (a: WBlock, b: WBlock): void => {
    now.set(a, b);
    if (a.k === "p" && b.k === "p" && a.pieces.length > 0) {
      const [x, y] = [[...allPieces([a])], [...allPieces([b])]];
      x.forEach((p, i) => p.k === "object" && y[i] !== undefined && now.set(p, y[i]));
    } else if (a.k === "sdt" && b.k === "sdt") a.blocks.forEach((x, i) => b.blocks[i] !== undefined && pair(x, b.blocks[i]));
    else if (a.k === "tbl" && b.k === "tbl")
      a.rows.forEach((r, i) => {
        const s = b.rows[i];
        if (s === undefined) return;
        now.set(r, s);
        r.cells.forEach((c, k) => {
          const d = s.cells[k];
          if (d === undefined) return;
          now.set(c, d);
          c.blocks.forEach((x, q) => d.blocks[q] !== undefined && pair(x, d.blocks[q]));
        });
      });
  };
  for (let k = from; k < to; k++) {
    const [a, b] = [was.story.blocks[k], story.blocks[k]];
    if (a !== undefined && b !== undefined && a !== b) pair(a, b);
  }
  return now;
}

/** What of the story's model a block names. */
function elementsOf({ source: s, body }: ViewBlock): readonly object[] {
  const own = s.k === "p" || s.k === "sect" ? [s.para] : s.k === "tbl" ? [s.table] : s.k === "sdt" ? [s.sdt] : s.k === "object" ? [s.piece, s.para] : [s.row, s.table, ...(s.cell === undefined ? [] : [s.cell])];
  if (body.k === "text" && body.gone !== undefined) return [...own, ...body.gone];
  return body.k === "opaque" && body.held !== undefined ? [...own, ...body.held.map((h) => h.para)] : own;
}

function isSame(a: ViewBlock, b: ViewBlock): boolean {
  if (a.source.k !== b.source.k || !samePath(a.path, b.path)) return false;
  const [x, y] = [elementsOf(a), elementsOf(b)];
  if (x.length !== y.length || x.some((e, i) => e !== y[i])) return false;
  return a.kind === b.kind && a.ordinal === b.ordinal && saysTheSame(a.place, b.place) && saysTheSame(a.editable, b.editable) && saysTheSame(a.body, b.body);
}
const samePath = (a: BlockPath, b: BlockPath): boolean => a.length === b.length && a.every((x, i) => x === b[i]);

/** An earlier draft's blocks, each of the element that stands in the story now. */
function movedBlocks(were: readonly ViewBlock[], now: ReadonlyMap<object, object>): readonly ViewBlock[] {
  if (now.size === 0) return were;
  const of = <T extends object>(x: T): T => (now.get(x) as T | undefined) ?? x;
  return were.map((v): ViewBlock => {
    if (!elementsOf(v).some((x) => now.has(x))) return v;
    const s = v.source;
    const source = ((): ViewSource => {
      switch (s.k) {
        case "p":
        case "sect":
          return { ...s, para: of(s.para) };
        case "tbl":
          return { ...s, table: of(s.table) };
        case "row":
          return { ...s, row: of(s.row), table: of(s.table), ...(s.cell === undefined ? {} : { cell: of(s.cell) }) };
        case "sdt":
          return { ...s, sdt: of(s.sdt) };
        case "object":
          return { ...s, piece: of(s.piece), para: of(s.para) };
      }
    })();
    const { body } = v;
    if (body.k === "text" && body.gone !== undefined) return { ...v, source, body: { ...body, gone: body.gone.map(of) } };
    if (body.k === "opaque" && body.held !== undefined)
      return { ...v, source, body: { ...body, held: body.held.map((h) => ({ ...h, para: of(h.para) })) } };
    return { ...v, source };
  });
}

/** A story as shown. A long one goes on from an earlier draft of it, where no note's number may have changed. */
function* flat(story: Story, wdoc: WDoc): Steps<Flat> {
  const long = story.blocks.length > STEP && story.scope === "body" && wdoc.noteNumbers.size === 0;
  const from = long ? earlier(story.named.t, (t) => FLATS.get(t)) : null;
  const was = from !== null && from.was.wdoc.sheet === wdoc.sheet && from.was.wdoc.numbering === wdoc.numbering ? from.was : null;
  const f = yield* new Flattener(story, wdoc).run(was);
  if (long) FLATS.set(story.named.t, f);
  return f;
}

const besideBy = keptSteps<StoryView>();
/** The view of a story: that of an earlier draft for a header or footer, of which a long file can have a hundred, where it reads the same. */
export function* flatSteps(story: Story, wdoc: WDoc): Steps<StoryView> {
  if (!/^(?:hdr|ftr)/u.test(story.scope)) return yield* flattened(story, wdoc);
  const by = [story.scope, JSON.stringify(story.shows), [...story.rels].join(), wdoc.sheet, wdoc.numbering, wdoc.restricted, [...wdoc.noteNumbers].join(), ...story.blocks];
  return yield* besideBy(story.named, by, () => flattened(story, wdoc));
}

function* flattened(story: Story, wdoc: WDoc): Steps<StoryView> {
  yield;
  const f = yield* flat(story, wdoc);
  yield;
  const lock = storyLock(story.scope, wdoc, f.blocks);
  const closed: Editability = { edit: false, why: "protected_part" };
  return {
    scope: story.scope,
    part: story.part,
    blocks: lock === null ? f.blocks : f.blocks.map((b) => ({ ...b, editable: closed })),
    counted: f.counted,
    total: f.total,
    editable: lock === null ? storyEditability(story.scope) : closed,
    lock,
    ...(story.shows === undefined ? {} : { shows: story.shows }),
  };
}
