// The reference holders' shapes. holders.ts registers one holder per kind; each holder reads the draft and returns
// the splices of its part text, never writing, so a structural op asks every holder before anything is written and
// any refusal writes nothing.
import { later } from "../later.ts";
import type { OpenDocument, RefusalReason } from "@agentic-office/contracts";
import type { CellAt, OpId, PartName, SheetKey } from "@agentic-office/types";
import type { StructuredReading } from "../formula/structured.ts";
import type { WorkbookModel } from "../sml/index.ts";
import type { XmlSplice } from "../xml/index.ts";
import type { Change } from "./span.ts";

export type HolderKind =
  | "cells"
  | "formula_attrs"
  | "names"
  | "merges"
  | "conditional"
  | "validation"
  | "hyperlinks"
  | "autofilter"
  | "tables"
  | "dimension"
  | "views"
  | "cols"
  | "breaks"
  | "ignored_errors"
  | "protected_ranges"
  | "ext_x14"
  | "notes"
  | "threaded_comments"
  | "drawings"
  | "chart_series"
  | "pivot_sources";

/** A sheet renamed: every formula, name, rule, table formula, hyperlink, chart reference and pivot source that names it. */
export interface SheetRename {
  readonly kind: "rename";
  readonly op: OpId;
  /** The op's place in the batch, which refusals name. */
  readonly index: number;
  readonly sheet: SheetKey;
  readonly from: string;
  readonly to: string;
}
/** A sheet deleted. position: its index in <sheets>, which localSheetId counts. */
export interface SheetRemoval {
  readonly kind: "delete_sheet";
  readonly op: OpId;
  readonly index: number;
  readonly sheet: SheetKey;
  readonly name: string;
  readonly position: number;
  /** What reads it is left with #REF!, as Excel leaves it. */
  readonly breaks?: true;
}
/** Headings of one table reworded: every formula, name, rule and table formula that names the columns (headings.ts). */
export interface ColumnRename {
  readonly kind: "rename_columns";
  readonly op: OpId;
  readonly index: number;
  /** The table's sheet. */
  readonly sheet: SheetKey;
  readonly table: string;
  /** Each column's new name by the one it had, folded: all at once, as two columns may trade theirs. */
  readonly names: ReadonlyMap<string, string>;
  /** The table's own new name, where it takes one. */
  readonly to?: string;
  /** Which of the references to it name what a delete takes, and have #REF! in their place; all of them where it goes whole. */
  readonly gone?: ((reads: StructuredReading) => boolean) | "all";
  /** Formula cells the batch wrote, by "sheet!row,col", which name the columns as they are now. */
  readonly keep: ReadonlySet<string>;
}
export type TabChange = SheetRename | SheetRemoval | ColumnRename;
export type HolderOp = "shift" | TabChange["kind"];
export type AnyChange = HolderChange | TabChange;

export const opOf = (c: AnyChange): HolderOp => ("kind" in c ? c.kind : "shift");

/** One reader for would_break_references. */
export interface BrokenRef {
  readonly at: string;
  readonly formula: string;
  readonly reads: string;
  readonly label: string | null;
}

export interface HolderBook {
  readonly doc: OpenDocument;
  readonly model: WorkbookModel;
}
/** A line change as one op of a batch makes it: `index` is the op's place in the batch, which refusals name. */
export interface HolderChange extends Change {
  readonly op: OpId;
  readonly index: number;
  /** A column insert's header, which names the first new column of a table it lands in. */
  readonly header?: string;
  /** Formula cells that stay as they are, by "sheet!row,col": the batch before wrote them as they are to read. */
  readonly keep?: ReadonlySet<string>;
  /** A delete that leaves #REF! where a formula read what goes, as Excel does: somebody took the lines out knowingly. */
  readonly breaks?: true;
}

/** Of a worksheet: splices of what stands round its rows, by the places of its text without them (roundTokens). */
export interface PartSplices {
  readonly part: PartName;
  readonly splices: readonly XmlSplice[];
}
/** Splices of one piece of a worksheet's rows, by the places of its own text. */
export interface PieceEdit {
  readonly part: PartName;
  readonly piece: number;
  readonly splices: () => readonly XmlSplice[];
}
/** A reference rewritten, as the receipt lists it: { at "Lines!E213", holder "cells", now "=SUM(E5:E212)" }. */
export interface Rewrite {
  readonly at: string;
  readonly holder: HolderKind;
  readonly now: string;
  readonly where: string | null;
}
export interface Widened {
  readonly at: string;
  readonly from: string;
  readonly to: string;
  /** The formula cell that grew; a rule's range or a name has none. */
  readonly cell?: CellAt;
}
/**
 * References rewritten, in order. A row put into a long list rewrites a formula in every row under it: what those say is
 * made as somebody reads them.
 */
export class Rewrites {
  readonly #parts: { readonly count: number; readonly all: () => readonly Rewrite[] }[] = [];

  push(r: Rewrite): void {
    this.#parts.push({ count: 1, all: () => [r] });
  }

  /** `count` of them, which `make` makes. */
  later(count: number, make: () => readonly Rewrite[]): void {
    if (count > 0) this.#parts.push({ count, all: later(make) });
  }

  add(others: Rewrites): void {
    for (const p of others.#parts) this.#parts.push(p);
  }

  get count(): number {
    return this.#parts.reduce((n, p) => n + p.count, 0);
  }

  first(most: number): Rewrite[] {
    const out: Rewrite[] = [];
    for (const p of this.#parts) {
      if (out.length >= most) break;
      for (const r of p.all().slice(0, most - out.length)) out.push(r);
    }
    return out;
  }

  all(): Rewrite[] {
    return this.first(Infinity);
  }
}

/** A formula cell whose value a change may move, at its place after the change: every other only follows what it reads. */
export interface RewrittenCell {
  readonly at: CellAt;
  /** Rule 6 grew it, so its text is not the plain shift and the effect declares it. */
  readonly grown: boolean;
  /** Its value may change: a reference took or lost lines. A reference that only moved reads the same cells, so the
   * formula is no seed of recalculation. */
  readonly seed: boolean;
  /** Its value may change by its place alone: it has ROW, COLUMN, CELL, OFFSET or INDIRECT. */
  readonly placed: boolean;
}

export interface HolderEdits {
  readonly splices: readonly PartSplices[];
  readonly pieces: readonly PieceEdit[];
  /** What went with deleted lines: "conditional format F5:F211". */
  readonly removed: readonly string[];
  readonly broken: readonly BrokenRef[];
  readonly cells: readonly RewrittenCell[];
  readonly rewrites: Rewrites;
  readonly widened: readonly Widened[];
  /** Cells with a shared string that a delete took. */
  readonly strings: number;
  /** Cells whose input the change rewrote beyond what the formula shifter gives, which the effect declares: a data
   * table master whose input cells moved. */
  readonly declared: readonly CellAt[];
}
export type HolderResult = HolderEdits | { readonly refused: RefusalReason };

export interface ReferenceHolder {
  readonly kind: HolderKind;
  readonly ops: readonly HolderOp[];
  /** rewriteAll asks a holder only for the kinds of change its ops lists, so a holder whose ops is ["shift"] may take
   * its parameter as a HolderChange. */
  rewrite(book: HolderBook, change: AnyChange): HolderResult;
}

/** A holder's edits as it collects them. */
export class EditsBuilder {
  readonly removed: string[] = [];
  readonly broken: BrokenRef[] = [];
  readonly cells: RewrittenCell[] = [];
  readonly rewrites: Rewrites = new Rewrites();
  readonly widened: Widened[] = [];
  strings = 0;
  readonly declared: CellAt[] = [];
  readonly pieces: PieceEdit[] = [];
  private readonly byPart = new Map<PartName, XmlSplice[]>();

  splice(part: PartName, ...splices: readonly (XmlSplice | null)[]): void {
    this.spliceAll(part, splices);
  }

  /** A sheet's splices, one per row and cell a change renumbers: hundreds of thousands, too many to spread into a
   * call's arguments, which overflows the stack. */
  spliceAll(part: PartName, splices: readonly (XmlSplice | null)[]): void {
    const list = this.byPart.get(part) ?? [];
    for (const s of splices) if (s !== null) list.push(s);
    if (list.length > 0) this.byPart.set(part, list);
  }

  done(): HolderEdits {
    return {
      splices: [...this.byPart].map(([part, splices]) => ({ part, splices })),
      pieces: this.pieces,
      removed: this.removed,
      broken: this.broken,
      cells: this.cells,
      rewrites: this.rewrites,
      widened: this.widened,
      strings: this.strings,
      declared: this.declared,
    };
  }
}

export const NO_EDITS: HolderEdits = new EditsBuilder().done();
