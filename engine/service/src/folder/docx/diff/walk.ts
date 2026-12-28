import type { AnchorId, DocOp, NewBlock } from "@agentic-office/types";
import type { InlineToken } from "@agentic-office/contracts";
import type { FolderSwitches } from "@agentic-office/contracts/folder";
import { tokensMatchText } from "@agentic-office/contracts/marks";
import { carried } from "./attach.ts";
import { deletions } from "./deletions.ts";
import { cellsLook, likeFaces, lookChange, newLookOps } from "./looks.ts";
import type { BaseEntry, BaseView } from "./base.ts";
import { diffBlock, styleTaken, tagOf, type BlockContext, type ListFields } from "./block.ts";
import { copied, LIKE } from "./faces.ts";
import type { Collect } from "./collect.ts";
import type { HeldAtoms } from "./held-atoms.ts";
import { copiesOf, madeIn, type Makes } from "./copies.ts";
import { HEADER_FOOTER_FILE } from "../parse/file.ts";
import { isEquationLine, kindsIn, likeOf, tableLike } from "./like.ts";
import { listPlan, startFields } from "./list-plan.ts";
import { madeStories } from "./made.ts";
import { kindOfLabel } from "./lists.ts";
import { markSpans } from "./marks.ts";
import { blockText, untyped, type BlockLine } from "./line.ts";
import {
  endsIn,
  isSectionLine,
  newBreak,
  pageGiven,
  sectionSetups,
  type LastSetup,
} from "./section-lines.ts";
import { sectionPlan, type SectionPlan } from "./section-plan.ts";
import { newItem, type ItemsIn } from "./new-item.ts";
import { newProblems, refusedNew } from "./new-refusal.ts";
import { noteOps } from "./new-notes.ts";
import { computes, newTokens } from "./new-text.ts";
import { underIt } from "./moved-as-is.ts";
import { addedTo, movedLine, movedWhole } from "./moved-line.ts";
import { problem, spacer, tableShape, type Refusal } from "./problems.ts";
import { replacements, replaceTable, type Beside } from "./replace.ts";
import { diffTable, rowsOf } from "./rows.ts";
import { moveRows } from "./row-moved.ts";
import { moveBlock } from "./table-moved.ts";
import { diffNested, isNested, nestedLines, tableRuns, type RunAt } from "./nested.ts";
import { keepOf, rowsKeep } from "./table-keep.ts";
import { newTable, tableFields } from "./new-cells.ts";
import { moreThanWords } from "./rows-leave.ts";
import { asLeft, newTableLine } from "./table-line.ts";
import { newTableCells } from "./moved-cells.ts";
import { spaceUnder } from "./after-table.ts";
import { apartOf, isTableLine, laysOut, partings, type Partings } from "./apart.ts";
import { besideItem, placeOf } from "./place.ts";
import { wordless } from "./mark-look.ts";
import { showsEmpty } from "./empty-line.ts";
import { emptyLike, spacedLine } from "./spacer.ts";
import { isOwn, type Entry, type Seq } from "./seq.ts";
import { withTrail } from "./text.ts";

/** A moved line's block text, whose trailing spaces its new block keeps (read.ts drops them); null if not moved. */
const movedText = (e: Entry | undefined, moved: AnchorId | null): string | null =>
  moved !== null && e?.from !== undefined && "text" in e.from.block ? e.from.block.text : null;

/** Whether an entry is its block's own line as ao wrote it, which asks for nothing. */
const untouched = (e: Entry): boolean => e.base !== null && !e.refused && untyped(e.line, e.base.line);

class SeqWalk {
  private readonly view: BaseView;
  private readonly seq: Seq;
  private readonly sw: FolderSwitches;
  private readonly items: ItemsIn;
  private readonly elsewhere: ReadonlySet<string>;
  private readonly copies: Makes;
  private readonly out: Collect;
  /** The tables whose rows no longer fit them, which this save replaces. */
  private replacing: ReadonlyMap<AnchorId, Beside> = new Map();
  /** What the section lines' link words are read against once the save's breaks are made. */
  private plan: SectionPlan = { links: new Map(), last: null };
  /** The end line's set_section, until the insert that makes the last part's first new block takes it. */
  private last: LastSetup | null = null;
  /** The entry under the last new table of data, whose line stands off it (after-table.ts); -1: none. */
  private under = -1;
  /** The empty lines that part two tables, and the tables' first lines after them (apart.ts). */
  private readonly parts: Partings;

  constructor(
    view: BaseView,
    seq: Seq,
    deleted: readonly BaseEntry[],
    sw: FolderSwitches,
    atoms: HeldAtoms,
    out: Collect,
  ) {
    this.view = view;
    this.items = { view, seq, deleted };
    this.seq = seq;
    this.sw = sw;
    // The body's fields a line may copy, as a copy stays in its part; one cut and typed elsewhere is a copy there. A
    // header or footer's line may type a page field (copies.ts).
    const body = seq.group === "body";
    this.copies = copiesOf(
      body ? (view.base.copies ?? []) : [],
      body && sw.expressible.has("set_equation"),
      seq.group === HEADER_FOOTER_FILE,
      view.links === true,
      body && sw.expressible.has("fill_place"),
      (t) => body && sw.expressible.has("set_ref") && !atoms.moved.has(t),
    );
    this.elsewhere = new Set([...atoms.elsewhere].filter((a) => !this.copies.has(a)));
    this.out = out;
    this.parts = partings(seq);
  }

  ctx(k: number): BlockContext {
    const cells = cellsLook(this.seq.entries[k]);
    return {
      ...(cells === null ? {} : { cells }),
      expressible: this.sw.expressible,
      elsewhere: this.elsewhere,
      copies: this.copies,
      equations: (anchor) => this.view.base.equations?.get(anchor) ?? [],
      typedMarks: this.sw.newWordMarks === "typed",
      onlyAsked: this.sw.onlyAsked === true,
      faces: (anchor) => this.view.base.faces?.get(anchor),
      defaultStyle: (key) => this.view.defaults.get(key),
      headingStyle: (level) => {
        for (const { block } of this.view.base.blocks.values())
          if (block.kind === "heading" && block.headingLevel === level) return block.style;
        return `Heading ${level}`;
      },
      listOf: (level) => {
        const p = listPlan(this.seq.entries, k, level);
        if ("like" in p) return { like: p.like };
        if ("join" in p) return { like: p.join, level: level - 1 };
        if ("joinNew" in p) return null;
        if ("start" in p) return startFields(p, level);
        const starter = this.seq.entries[p.after]?.base?.anchor;
        return starter === undefined ? null : { like: starter, level: level - 1 };
      },
      ...(this.seq.entries[k]?.reform === true ? { reform: true } : {}),
    };
  }

  /** The end of the run of entries from `k` that `same` holds for. */
  private runEnd(k: number, same: (e: Entry) => boolean): number {
    let end = k;
    while (end < this.seq.entries.length && same(this.seq.entries[end] as Entry)) end++;
    return end;
  }

  /** The table runs of every stretch of table lines, before a look is read off their lines. */
  private allRuns(): RunAt[] {
    const out: RunAt[] = [];
    let k = 0;
    while (k < this.seq.entries.length) {
      if (!isTableLine(this.seq.entries[k] as Entry)) {
        k++;
        continue;
      }
      const end = this.runEnd(k, isTableLine);
      out.push(...this.runsIn(k, end));
      k = end;
    }
    return out;
  }

  run(): void {
    const outer = this.allRuns().filter((r) => r.nested !== true);
    this.replacing = replacements(this.view, this.seq, outer);
    for (const [k, e] of this.seq.entries.entries()) {
      const b = e.base?.block;
      if (b?.kind === "table" ? this.replacing.has(b.anchor) || e.readOwn === true : isOwn(e)) continue;
      // A section break's [ ] is its page setup (sections.ts).
      if (b?.kind === "section_mark" && isSectionLine(e.line)) continue;
      const was = e.base?.line;
      const taken =
        was?.kind === "block" && e.line.kind === "block"
          ? styleTaken(was, e.line, this.ctx(k))
          : null;
      const look = e.refused ? null : lookChange(this.view, e, taken);
      if (look !== null) this.out.change(this.out.key(e.line.at), look);
    }
    this.plan = sectionPlan(this.view, this.seq, this.sw);
    this.last = sectionSetups(this.view, this.seq, this.sw, this.plan, this.out);
    const isNew = (e: Entry): boolean =>
      !isTableLine(e) && e.base === null && !e.refused && e.made === undefined;
    let k = 0;
    while (k < this.seq.entries.length) {
      const e = this.seq.entries[k] as Entry;
      // A line of words as it was, which nothing goes with.
      const asWas = isOwn(e) && e.line.kind === "block" && e.relocated === undefined && (e.notes ?? []).length === 0;
      if (asWas || this.parts.separators.has(e)) {
        k++;
        continue;
      }
      const tables = isTableLine(e);
      if (tables || isNew(e)) {
        const end = this.runEnd(k, tables ? isTableLine : isNew);
        if (tables) this.tables(k, end);
        else this.inserts(k, end);
        k = end;
        continue;
      }
      this.block(e, k);
      k++;
    }
    madeStories(this.view, this.seq, this.copies, this.out);
  }

  /** A paired text block's line against its base line. */
  private block(e: Entry, k: number): void {
    const b = e.base?.block;
    if (e.refused || e.line.kind !== "block" || e.base?.line.kind !== "block") return;
    if (b === undefined || !("text" in b)) return;
    if (untouched(e) && (e.notes ?? []).length === 0 && e.relocated === undefined) return;
    const o = diffBlock(b, e.base.line, e.line, this.ctx(k));
    for (const c of o.changes) this.out.change(this.out.key(e.line.at), c);
    this.out.problems.push(...o.problems);
    this.out.notes.push(...o.notes);
    // A new note goes on the words the line's text change leaves, in the construct batch after it (cut.ts).
    const notes = noteOps(e.notes, b.anchor);
    if (notes.length > 0 && o.problems.length === 0)
      this.out.change(this.out.key(e.line.at), {
        c: "format",
        anchor: b.anchor,
        at: e.line.at,
        ops: notes,
      });
    const onIt = underIt(this.view, this.seq, k)?.length ?? 0;
    if (e.relocated !== undefined)
      moveBlock(this.view, this.seq, this.parts.separators, k, k + 1 + onIt, {}, this.out);
  }

  private runsIn(from: number, to: number): RunAt[] {
    return tableRuns(this.seq.entries, from, to, this.parts.parted);
  }

  /** The empty paragraphs a new table from entry `first` to before `end` asks for beside it, noted (apart.ts). */
  private apart(first: number, end: number): Pick<NewBlock, "apart"> {
    const asked = apartOf(this.seq, this.parts.separators, first, end);
    const at = this.seq.entries[first]?.line.at;
    if (asked.apart !== undefined && at !== undefined)
      this.out.notes.push({ note: "table_apart", at });
    return asked;
  }

  private tables(from: number, to: number): void {
    for (const r of this.runsIn(from, to)) {
      // A table in a cell takes no keep of the engine's; a new one is refused (nested.ts).
      if (r.nested === true) {
        if (r.table !== null) diffNested(this.view, this.seq.group, r, this.ctx(r.first), this.out);
        continue;
      }
      const beside = r.table === null ? undefined : this.replacing.get(r.table);
      // A table moved whole keeps its own keep, which its line shows; a new or reshaped one is kept (table-keep.ts).
      const last = r.rows.at(-1);
      const moved = this.seq.entries[r.first]?.relocated !== undefined;
      let end = last === undefined ? to : this.seq.entries.indexOf(last, r.first) + 1;
      while (end < to && isNested(this.seq.entries[end] as Entry)) end++;
      const keep = moved ? {} : keepOf(this.seq.entries, end, r.rows.length);
      const head = this.seq.entries[r.first];
      const apart = r.table === null || moved || beside !== undefined ? this.apart(r.first, end) : {};
      if (beside !== undefined) {
        const own = head?.base?.block.kind === "table" ? head : undefined;
        const fields = { ...keep, ...apart };
        replaceTable(this.view, this.seq.group, r, own, beside, this.copies, this.out, fields);
        continue;
      }
      if (r.table !== null) {
        const before = this.out.size;
        const whole = r.rows.length === rowsOf(this.view, this.seq.group, r.table).length && r.rows.every(untouched);
        if (!whole) diffTable(this.view, this.seq.group, r, this.ctx(r.first), this.out, this.seq);
        const changed = this.out.since(before);
        const kept = this.sw.onlyAsked === true ? null : rowsKeep(this.view, this.seq.group, r, head, changed, this.seq.attach);
        if (kept !== null) this.out.keeps.push(kept);
        if (moved) moveBlock(this.view, this.seq, this.parts.separators, r.first, end, apart, this.out);
        else moveRows(this.view, r, this.out);
        continue;
      }
      const line = newTableLine(head, r.rows, this.out);
      if (line === null) continue;
      const made = newTable(this.view, r.rows, this.out, this.copies);
      if (made === null) continue;
      // Word ends the body with a paragraph: the core writes an empty one after a new table no line follows.
      if (this.seq.group === "body" && end === this.seq.entries.length && head !== undefined)
        this.out.notes.push({ note: "table_last", at: head.line.at });
      // A table of the document's own lines takes no look of a table to follow, and no keep of the engine's.
      // Rows of another table, one parted by a line among them (rows-leave.ts), keep to that table's look.
      const theirs = r.rows.find((e) => e.from?.block.kind === "row")?.from?.block;
      const from = this.seq.entries.find((e) => theirs?.kind === "row" && e.base?.anchor === theirs.table);
      const asked = line.tableStyle === undefined ? from?.base?.anchor : undefined;
      const near = asked ?? tableLike(this.seq.entries, r.first, line);
      const layout = laysOut(r.rows, made, near !== null, line.lined);
      const like = layout ? null : near;
      // The table it is like shows the style its line names, so it takes that with the rest of its look.
      const { tableStyle, ...rest } = line;
      const named = like !== null || tableStyle === undefined ? {} : { tableStyle };
      const parted = made.every((row) => row.some((cell) => cell.length > 1));
      if (!layout) this.under = end;
      const shaped = layout
        ? { layout: true as const, ...(parted ? { parted: true as const } : {}), ...apart }
        : { ...keep, ...apart };
      const rowAt = r.rows.map((e) => [this.seq.entries.indexOf(e), 0] as const);
      const ends = endsIn(this.last, new Map(rowAt));
      if (ends !== null) this.last = null;
      const words = line.lined?.words;
      const cells = newTableCells(this.view, r.rows, made, this.out, layout, words);
      const formats = [...cells, ...(ends?.ops ?? [])];
      // Lines moved into the table from the top of the body: it goes where the first stood, above their deletions,
      // so a tracked one's last struck mark meets a paragraph, not the table.
      const top = r.rows[0]?.moved === true ? r.rows[0].line.anchor : "new";
      const placed = placeOf(this.view, this.seq, r.first, r.first + r.rows.length);
      const where =
        placed.after === null && top !== "new" && this.out.copied.has(top)
          ? { after: null, before: top }
          : placed;
      this.out.change(this.out.key(r.rows[0]?.line.at ?? null), {
        c: "inserted",
        at: r.rows.map((e) => e.line.at),
        ...where,
        blocks: [
          {
            ...tableFields(r.rows, made),
            ...pageGiven(this.view, this.seq, end),
            ...(like === null ? {} : { like }),
            ...shaped,
            ...rest,
            ...asLeft(r.rows[0], from?.base ?? null, line.lined),
            ...named,
          },
        ],
        ...(formats.length === 0 ? {} : { formats }),
        ...(ends === null ? {} : { ends: ends.at }),
      });
    }
  }

  /**
   * A moved line's own block, which its new block copies, so it keeps its list, style and look; null when the line
   * changed its kind, which then picks as a new line.
   */
  private keptFrom(k: number, line: BlockLine): AnchorId | null {
    const e = this.seq.entries[k];
    const was = e?.from?.line;
    if (e?.from === undefined || was?.kind !== "block") return null;
    if (JSON.stringify(was.marker) !== JSON.stringify(line.marker)) return null;
    if (tagOf(was.meta) !== tagOf(line.meta)) return null;
    const b = e.from.block;
    const kind = "list" in b ? kindOfLabel(b.list?.label ?? null) : null;
    return e.kind === undefined || kind === null || e.kind === kind ? e.from.anchor : null;
  }

  /**
   * The style a new heading or tagged line takes once its block is made, when no line of the document has its kind
   * to copy: it copies a plain paragraph, then set_style gives it the heading's or the tag's style. A plain line
   * with no tag takes Normal, which every document defines: a new file's lines (ao new) have no paragraph to copy.
   */
  private newStyle(k: number, line: BlockLine): string | null {
    if (line.marker?.m === "heading") return this.ctx(k).headingStyle(line.marker.level);
    return tagOf(line.meta) ?? (line.marker === null ? "Normal" : null);
  }

  /**
   * The table of the table lines next to entry k, walking by `step` past new rows and the lines of a table in a cell;
   * null when k is no table line.
   */
  private tableNear(k: number, step: 1 | -1): AnchorId | null {
    for (let j = k; j >= 0 && j < this.seq.entries.length; j += step) {
      const e = this.seq.entries[j] as Entry;
      if (!isTableLine(e)) return null;
      if (isNested(e)) continue;
      const b = e.base?.block;
      if (b !== undefined) return b.kind === "row" ? b.table : b.anchor;
    }
    return null;
  }

  private refuseNew(line: BlockLine, refused: readonly Refusal[], plain: boolean): void {
    this.out.problems.push(...refusedNew(line, refused, plain));
  }

  /**
   * One new text line as a block, and the operations its block takes once made, by "@j", its index `j` in the insert;
   * null when it is refused (its problems told). `under`: the space a table above it asks, 0 for none.
   */
  private newBlock(
    k: number,
    line: BlockLine,
    slot: ReadonlyMap<number, number>,
    j: number,
    item: boolean,
    under: number,
  ): { readonly block: NewBlock; readonly formats: readonly DocOp[] } | null {
    const self = `@${j}` as AnchorId;
    const e = this.seq.entries[k] as Entry;
    const from = movedWhole(e);
    if (wordless(line) && from === null) {
      const like = emptyLike(this.view, this.seq.entries, k, line);
      if (like !== null) return { block: { text: "", like, copy: true }, formats: [] };
      const next = this.seq.entries[k + 1];
      if (!showsEmpty(line, next !== undefined && isTableLine(next))) {
        this.refuseEmpty(k, line);
        return null;
      }
    }
    const moved = this.keptFrom(k, line);
    const refused = newProblems(from === null ? line : addedTo(line, from), this.copies);
    if (from !== null && refused.length === 0) return this.movedBlock(k, e, from, j, under);
    const list =
      moved === null && line.marker?.m === "item"
        ? newItem(this.items, k, line, line.marker.level, slot)
        : null;
    const own = moved ?? (list === null ? likeOf(this.seq.entries, k, line) : null);
    const style = list !== null ? list.style : own === null ? this.newStyle(k, line) : null;
    const plain = () =>
      likeOf(this.seq.entries, k, { meta: [], marker: null, label: null, text: [] });
    const like = list?.like ?? own ?? (style === null ? null : plain());
    // A heading an outline numbers keeps its look, and takes the outline's list at its number's level (outline.ts).
    const outlined = this.seq.entries[k]?.outline;
    const heading =
      outlined !== undefined && line.marker?.m === "heading"
        ? newItem(this.items, k, line, outlined.level, slot).set
        : null;
    const set = list?.set ?? heading;
    // With nothing to copy, the block copies the list item it goes beside, in its list: a line with no - leaves it.
    const leave = like === null && style !== null && set === null && item;
    const formats: DocOp[] = [
      ...(set === null ? [] : [{ op: "set_list" as const, anchor: self, ...set }]),
      ...(style === null ? [] : [{ op: "set_style" as const, anchor: self, style }]),
      ...(leave ? [{ op: "set_list" as const, anchor: self, remove: true }] : []),
      ...(this.seq.entries[k]?.lettered === undefined
        ? []
        : [{ op: "set_list" as const, anchor: self, remove: true, keepIndent: true }]),
      ...noteOps(this.seq.entries[k]?.notes, self),
    ];
    if (like === null && formats.length === 0)
      refused.push({
        code: "no_model_block",
        capability: null,
        said: `No line of the document has this line's kind to copy, and no style can give it one. It has: ${kindsIn(this.seq.entries).join(", ")}. Write the line as one of those.`,
      });
    if (refused.length > 0) {
      this.refuseNew(line, refused, like === null && formats.length === 0);
      return null;
    }
    const looks = newLookOps(e, j, under, likeFaces(this.view, like));
    return { block: this.made(k, line, like, moved), formats: [...formats, ...looks] };
  }

  /** A new line with no words that is no paragraph, refused by itself: what is written around it is saved. */
  private refuseEmpty(k: number, line: BlockLine): void {
    // One that names a line to copy may lack its words, and the lines around it wait for them.
    if (!line.meta.some((m) => LIKE.test(m))) this.out.alone.push(line.at);
    const beside = spacedLine(this.view, this.seq.entries, k, this.ctx(k).headingStyle);
    this.out.problems.push(problem(spacer(beside), line.at, blockText(null, line), null));
  }

  /** A line moved whole, and its new notes; null when an edit of it is refused. */
  private movedBlock(
    k: number,
    e: Entry,
    from: BaseEntry,
    j: number,
    under: number,
  ): { readonly block: NewBlock; readonly formats: readonly DocOp[] } | null {
    const { reform: _none, ...ctx } = this.ctx(k);
    const made = movedLine(this.view, e, from, j, ctx, under);
    if (made === null) return null;
    this.out.problems.push(...made.problems);
    this.out.notes.push(...made.notes);
    if (made.problems.length > 0) return null;
    const notes = noteOps(e.notes, `@${j}` as AnchorId);
    return { block: made.block, formats: [...made.formats, ...notes] };
  }

  /** A new line's block, copying `like`; a moved one keeps its block's trailing spaces (read.ts drops them). */
  private made(
    k: number,
    line: BlockLine,
    like: AnchorId | null,
    from: AnchorId | null = null,
  ): NewBlock {
    const e = this.seq.entries[k];
    const moved = movedText(e, from);
    const { tokens, notes } = newTokens(line, e, computes(this.view, like));
    this.out.notes.push(...notes);
    const marks = markSpans(tokens);
    const words = tokensMatchText(tokens);
    const fields = madeIn(this.copies, words);
    const model = like === null ? undefined : this.view.entries.get(like)?.line;
    const whole =
      isEquationLine(line.text) && model?.kind === "block" && isEquationLine(model.text);
    return {
      text: moved === null ? words : withTrail(moved, words),
      ...(like === null ? {} : { like }),
      ...(marks.length === 0 ? {} : { marks }),
      ...(fields.length === 0 ? {} : { fields }),
      ...copied(like, moved, line.meta, whole),
    };
  }

  private inserts(from: number, to: number): void {
    // A line between two rows that rows-leave.ts could not part would land after the table's last row: refused.
    const split = this.tableNear(from - 1, -1);
    if (split !== null && split === this.tableNear(to, 1)) {
      const more = this.seq.entries.slice(to).flatMap((e) => {
        const b = e.base?.block;
        return b?.kind === "row" && b.table === split ? (moreThanWords(this.view, this.seq, e) ?? []) : [];
      })[0];
      const where = more === undefined ? "" : ` where a row under it holds more than words (${more})`;
      const said = `A line cannot split a table${where}; write it after the table's last row.`;
      for (const e of this.seq.entries.slice(from, to)) {
        if (e.line.kind !== "block") continue;
        const wrote = blockText(null, e.line);
        this.out.problems.push(problem(tableShape(said), e.line.at, wrote, wrote));
      }
      return;
    }
    const blocks: NewBlock[] = [];
    const formats: DocOp[] = [];
    const slot = new Map<number, number>();
    const at = [];
    const place = placeOf(this.view, this.seq, from, to);
    const item = besideItem(this.view, place);
    for (let k = from; k < to; k++) {
      const e = this.seq.entries[k] as Entry;
      if (isSectionLine(e.line)) {
        const self = `@${blocks.length}` as AnchorId;
        const links = this.plan.links.get(k) ?? {};
        const made = newBreak(this.seq, k, e.line, this.sw, this.out, self, links);
        if (made === null) continue;
        formats.push(...made.formats);
        blocks.push(made.block);
        slot.set(k, blocks.length - 1);
        at.push(e.line.at);
        continue;
      }
      if (e.line.kind !== "block") continue;
      const under = this.under === k ? spaceUnder(this.view, this.seq.entries, k) : 0;
      const made = this.newBlock(k, e.line, slot, blocks.length, item, under);
      if (made === null) continue;
      const text = made.block.text ?? "";
      const next = this.seq.entries[k + 1]?.line.at;
      const comments = carried(this.seq, e, blocks.length, text, this.sw.expressible, next);
      if (under > 0) this.out.notes.push({ note: "table_spaced", at: e.line.at });
      formats.push(...made.formats, ...comments);
      blocks.push(made.block);
      slot.set(k, blocks.length - 1);
      at.push(e.line.at);
    }
    if (blocks.length === 0) return;
    const ends = endsIn(this.last, slot);
    if (ends !== null) this.last = null;
    const all = [...formats, ...(ends?.ops ?? [])];
    this.out.change(this.out.key(at[0] ?? null), {
      c: "inserted",
      at,
      ...place,
      blocks,
      ...(all.length === 0 ? {} : { formats: all }),
      ...(ends === null ? {} : { ends: ends.at }),
    });
  }
}

export function walkSeq(
  view: BaseView,
  seq: Seq,
  deleted: readonly BaseEntry[],
  sw: FolderSwitches,
  atoms: HeldAtoms,
  out: Collect,
): void {
  const taken = nestedLines(view, seq, deleted, out);
  new SeqWalk(view, seq, deleted, sw, atoms, out).run();
  deletions(view, seq, taken, out);
}
